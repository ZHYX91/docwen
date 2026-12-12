import { segmentEvidence } from "./wire-bindings.js";
import { diagnostics, validateCompleted } from "./bundle.js";
import { encodeFrame } from "./frames.js";
import { fault, MachineError, remoteFailure, type Terminal } from "./session-errors.js";
import { bounded, Transport } from "./transport.js";
import type { Capability, JsonObject, Owner, Plan, PlanInput, ProgressSink, ServerIdentity, SessionOptions, StagedBundle } from "./types.js";
import { validateMessage, validateProgress, validateRequest, validateResult } from "./wire.js";

function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((yes, no) => { resolve = yes; reject = no; });
  // The terminal can arrive before write() has resolved.
  void promise.catch(() => {});
  return { resolve, reject, promise };
}
type Reply = ReturnType<typeof deferred<JsonObject>>;
type Pending = { method: string; params: JsonObject; capability: Capability | undefined; reply: Reply };
type Task = {
  request: PlanInput; plan: Plan; server: ServerIdentity; progress: ProgressSink | undefined; done: ReturnType<typeof deferred<Omit<StagedBundle, "captures">>>; sequence: number;
  sent?: boolean; id?: string; cancel?: Promise<JsonObject>; ended?: boolean;
};

const queryCodes = new Map<string, Set<string>>([
  ["file/inspect", new Set(["capability_unavailable", "file_not_found", "file_unreadable", "input_integrity_mismatch", "query_unavailable"])],
  ["health/check", new Set(["capability_unavailable", "query_unavailable"])],
  ["resource/list", new Set(["resource_invalid", "resource_unavailable", "capability_unavailable", "query_unavailable"])],
]);

export class Router {
  readonly transport: Transport;
  terminal: Terminal | undefined;
  private task?: Task;
  private next = 0;
  private readonly tasks = new Set<string>();
  private readonly pending = new Map<string, Pending>();
  private cancelling = false;
  private readonly interrupted = deferred<never>();
  progressPending = false;

  constructor(
    owner: Owner, private readonly options: SessionOptions,
    private readonly check: () => void, private readonly fail: (error: MachineError) => void,
  ) {
    this.transport = new Transport(owner, options, error => {
      this.interrupted.reject(error);
      fail(error);
    }, message => this.receive(message));
  }

  async call(method: string, params: JsonObject, capability?: Capability, prepare?: () => Promise<void>): Promise<JsonObject> {
    const id = String(++this.next);
    const message = { jsonrpc: "2.0", id, method, params };
    try {
      validateRequest(message, this.options.view, capability);
    } catch (error) {
      throw fault(error, method, "protocol");
    }
    const frame = encodeFrame(message);
    if (prepare) await prepare();
    const reply = deferred<JsonObject>();
    const written = this.transport.send(frame, () => {
      if (method !== "task/cancel") this.check();
      this.pending.set(id, { method, params, capability, reply });
      if (method === "task/execute") {
        this.task!.sent = true;
        this.terminal = "unconfirmed";
      }
    });
    const [, result] = await Promise.all([written, reply.promise]);
    return result;
  }

  async execute(request: PlanInput, plan: Plan, server: ServerIdentity, progress?: ProgressSink) {
    const task: Task = { request, plan, server, progress, done: deferred<Omit<StagedBundle, "captures">>(), sequence: 0 };
    this.task = task;
    await this.call("task/execute", { plan_id: plan.plan_id });
    return task.done.promise;
  }

  private receive(message: JsonObject) {
    const value = validateMessage(message);
    if ("method" in value) return this.notify(value.method, value.params);
    const pending = typeof value.id === "string" && this.pending.get(value.id);
    if (!pending) throw new MachineError("protocol", "response", "unknown_response");
    this.pending.delete(String(value.id));
    const { method, params, capability, reply } = pending;
    if ("error" in value) {
      const data = value.error.data;
      const incompatible = method === "initialize" && data?.code === "incompatible_protocol";
      const error = incompatible
        ? new MachineError("negotiation", method, "incompatible_protocol", false, undefined, undefined,
            undefined, false, Object.freeze({ sent_protocol: params.protocol!, received_protocol: data.received_protocol!,
              supported_protocol: data.supported_protocol!, server: data.server! }))
        : typeof data?.code === "string" && queryCodes.get(method)?.has(data.code)
          ? new MachineError("rpc", method, data.code)
          : remoteFailure(method, data?.task_error as JsonObject | undefined,
              method === "task/plan" ? segmentEvidence(data?.task_error as JsonObject | undefined, params,
                this.options.sourceLength) : undefined);
      if (method === "task/execute") {
        this.terminal = undefined;
        this.task!.ended = true;
        this.task!.done.reject(error);
      }
      reply.reject(error);
      this.fail(error);
      return;
    }
    try {
      if (method === "initialize") {
        const { protocol, server, artifact_bundle_schema: schema } = value.result;
        if (server && typeof server === "object" && "name" in server && server.name !== "DocWen") {
          throw new MachineError("negotiation", method, "unexpected_server");
        }
        if (protocol && typeof protocol === "object" && "minor" in protocol && "major" in protocol &&
            "name" in protocol && (protocol.name !== "docwen.machine" || protocol.major !== 2 ||
            protocol.minor !== (this.options.view === "2.0" ? 0 : 1))) {
          throw new MachineError("negotiation", method, "unexpected_protocol");
        }
        if (typeof schema === "string" && schema !== "docwen.artifact_bundle.v3") {
          throw new MachineError("negotiation", method, "unexpected_bundle_schema");
        }
      }
      validateResult(method, value.result, params, this.options.view, capability);
      if (method === "task/execute") {
        const id = value.result.task_id as string;
        if (this.tasks.has(id)) throw new MachineError("protocol", method, "duplicate_task");
        this.tasks.add(id);
        this.task!.id = id;
        if (this.cancelling) this.cancel(this.task!);
      }
      if (method === "task/cancel" && value.result.task_id !== this.task?.id) {
        throw new MachineError("protocol", method, "cancel_mismatch");
      }
      reply.resolve(value.result);
    } catch (error) {
      reply.reject(fault(error, method, "protocol"));
      throw error;
    }
  }

  private notify(method: string, params: JsonObject) {
    const task = this.task;
    const sequence = params.sequence as number;
    if (!task?.id || task.ended || params.task_id !== task.id || !Number.isSafeInteger(sequence) || sequence <= task.sequence) {
      throw new MachineError("protocol", method, "unexpected_notification");
    }
    task.sequence = sequence;
    if (method === "task/progress") {
      const progress = validateProgress(params);
      if (!this.cancelling && task.progress) {
        try {
          this.check();
          const returned: unknown = task.progress(progress);
          // Progress sinks are synchronous. Never accumulate unbounded promises behind the reader.
          if (typeof (returned as { then?: unknown } | null)?.then === "function") {
            this.progressPending = true;
            const done = () => { this.progressPending = false; };
            void Promise.resolve(returned).then(done, done);
            this.fail(new MachineError("host", "progress", "async_progress_sink"));
          }
        } catch (error) {
          this.fail(fault(error, "progress"));
        }
      }
      return;
    }
    if (method === "task/completed") {
      const result = validateCompleted(params, { taskId: task.id, server: task.server, request: task.request,
        plan: task.plan, limits: this.options.limits, sourceLength: this.options.sourceLength });
      task.ended = true;
      this.terminal = "completed";
      task.done.resolve(result);
    } else {
      const notes = diagnostics(params.diagnostics, task.request.inputs, undefined, this.options.sourceLength ?? (() => NaN));
      const error = method === "task/failed" ? remoteFailure(method, params.error as JsonObject, undefined, notes)
        : new MachineError("cancelled", method, "task_cancelled", false, undefined, undefined, undefined,
            false, undefined, undefined, notes);
      task.ended = true;
      this.terminal = method === "task/failed" ? "failed" : "cancelled";
      task.done.reject(error);
      this.fail(error);
    }
  }

  private cancel(task: Task) {
    if (!task.id || task.ended || task.cancel) return;
    task.cancel = this.call("task/cancel", { task_id: task.id });
    void task.cancel.catch(error => {
      const failure = fault(error, "task/cancel", "protocol");
      this.interrupted.reject(failure);
      this.fail(failure);
    });
  }

  interrupt() {
    this.cancelling = true;
    if (this.task?.sent) this.cancel(this.task);
  }

  async settle() {
    const task = this.task;
    if (!task?.sent || (task.ended && !task.cancel)) return;
    // Admission may still be in flight. The reader sends cancel immediately on acceptance.
    const wait = async () => {
      await task.done.promise.catch(() => {});
      await task.cancel;
    };
    await bounded(() => Promise.race([wait(), this.interrupted.promise]), this.options.cancelGraceMs, "cancel");
  }

  dispose() {
    const error = new MachineError("transport", "close", "session_closed");
    for (const request of this.pending.values()) request.reply.reject(error);
    this.pending.clear();
    this.task?.done.reject(error);
  }
}
