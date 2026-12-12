import { captureValidated, diagnostics } from "./bundle.js";
import { encodeJsonObject, parseJsonObject } from "./json.js";
import { fault, MachineError, type CloseReport } from "./session-errors.js";
import { Router } from "./session-router.js";
import { analyze, bound } from "./wire-options.js";
import { equal } from "./wire-values.js";
import { bounded } from "./transport.js";
import type {
  Capability, JsonObject, Params, Plan, PlanInput, ReadMethod, ResultOf, Session, SessionOptions, Stage,
} from "./types.js";

export { MachineError } from "./session-errors.js";
export type { Category, CloseReport, Terminal } from "./session-errors.js";

const snapshot = (data: JsonObject) => parseJsonObject(encodeJsonObject(data));
const reads = new Set(["capability/list", "health/check", "resource/list", "file/inspect"]);
const timerLimit = 2_147_483_647;

function validate(options: SessionOptions) {
  const timers = [options.queryTimeoutMs, options.cancelGraceMs, options.closeTimeoutMs, options.terminateTimeoutMs];
  const { artifacts, entries, relations, artifactBytes, totalBytes } = options.limits;
  if (!["2.0", "2.1"].includes(options.view) || !Number.isFinite(options.deadline) ||
      timers.some(n => !Number.isSafeInteger(n) || n <= 0 || n > timerLimit) ||
      [options.stderrBytes, artifacts, entries, relations, artifactBytes, totalBytes].some(n => !Number.isSafeInteger(n) || n < 0)) {
    throw new MachineError("limit", "startup", "invalid_options");
  }
}

type Binding = { request: PlanInput; stage: Stage; root: string };

type Analysis = { source: PlanInput["inputs"][number]; options: JsonObject; effective: JsonObject; digest: string };

function sharedOptions({ resource_bindings, proofread, ...shared }: JsonObject) {
  return shared;
}

function requireAnalysis(matches: boolean) {
  if (!matches) throw new MachineError("integrity", "task/plan", "markdown_analysis_mismatch");
}

export async function withMachine<T>(options: SessionOptions, work: (session: Session) => Promise<T>): Promise<T> {
  validate(options);
  const config = options;
  options = Object.freeze({
    view: config.view, client: config.client, signal: config.signal, deadline: config.deadline,
    queryTimeoutMs: config.queryTimeoutMs, cancelGraceMs: config.cancelGraceMs, closeTimeoutMs: config.closeTimeoutMs,
    terminateTimeoutMs: config.terminateTimeoutMs, stderrBytes: config.stderrBytes, limits: Object.freeze({ ...config.limits }),
    now: config.now.bind(config), start: config.start.bind(config), acceptsVersion: config.acceptsVersion.bind(config),
    recheck: config.recheck.bind(config), ...(config.sourceLength && { sourceLength: config.sourceLength.bind(config) }),
  });
  const controller = new AbortController();
  const signal = controller.signal;
  let primary: MachineError | undefined;
  let router: Router | undefined;
  let revoked = false;
  let busy = false;
  let callbacks = 0;
  let phase = "startup";
  const fail = (error: MachineError) => {
    if (!primary) {
      primary = error;
      router?.interrupt();
      controller.abort(error);
    }
  };
  const cancel = () => fail(new MachineError("cancelled", phase, "cancel_requested"));
  const remaining = () => {
    const ms = options.deadline - options.now();
    if (!Number.isFinite(ms) || ms <= 0) throw new MachineError("timeout", phase, "deadline_exceeded");
    return Math.min(ms, timerLimit);
  };
  let operationDeadline = Infinity;
  function check() {
    signal.throwIfAborted();
    if (revoked) throw new MachineError("host", "close", "session_closed");
    remaining();
    if (options.now() >= operationDeadline) throw new MachineError("timeout", phase, phase + "_timeout");
  }
  async function track<R>(callback: () => Promise<R>) {
    check();
    callbacks++;
    try {
      return await callback();
    } finally {
      callbacks--;
    }
  }
  function operation<R>(name: string, run: () => Promise<R>): Promise<R> {
    const perform = async () => {
      check();
      if (busy) throw new MachineError("busy", name, "session_busy");
      busy = true;
      phase = name;
      if (router) router.terminal = undefined;
      try {
        const timeout = name === "task/execute" ? timerLimit : options.queryTimeoutMs;
        operationDeadline = options.now() + timeout;
        const ms = Math.min(remaining(), timeout);
        const value = await bounded(run, ms, name, signal);
        check();
        return value;
      } catch (error) {
        fail(fault(error, name));
        throw primary;
      } finally {
        operationDeadline = Infinity;
        busy = false;
        phase = "work";
      }
    };
    const result = perform();
    // An unawaited operation is rejected at the work boundary. Observe its rejection even then.
    void result.catch(() => {});
    return result;
  }

  async function run() {
    const client = snapshot(options.client);
    check();
    // No cancellation race may separate process creation from installing its drain and close path.
    const owner = options.start(signal);
    const rpc = router = new Router(owner, options, check, fail);
    phase = "ready";
    void owner.ready.catch(() => {});
    await bounded(() => owner.ready, remaining(), phase, signal);
    check();
    phase = "initialize";
    operationDeadline = options.now() + options.queryTimeoutMs;
    const helloMs = Math.min(remaining(), options.queryTimeoutMs);
    const hello = await bounded(() => rpc.call("initialize", {
      protocol: { name: "docwen.machine", major: 2, minor: options.view === "2.0" ? 0 : 1 },
      client, features: { progress: true, cancellation: true },
    }), helloMs, phase, signal);
    check();
    operationDeadline = Infinity;
    const server = hello.server as Session["server"];
    if (options.acceptsVersion(server.version) !== true) throw new MachineError("negotiation", phase, "unsupported_version");
    let capabilities = new WeakSet<Capability>();
    const plans = new Map<Plan, Binding>();
    const planIds = new Set<string>();
    const roots = new Set<string>();
    let latestAnalysis: Analysis | undefined;
    const stages = new WeakSet<Stage>();

    const session: Session = {
      server,
      query<M extends ReadMethod>(method: M, params: Params<M>) {
        return operation(method, async () => {
          if (!reads.has(method)) throw new MachineError("protocol", "query", "unsupported_method");
          const result = await rpc.call(method, snapshot(params));
          if (method === "capability/list") {
            capabilities = new WeakSet((result as ResultOf<"capability/list">).capabilities);
          }
          return result as ResultOf<M>;
        });
      },
      plan(input, stage) {
        return operation("task/plan", async () => {
          const capability = input.capability;
          if (!capabilities.has(capability)) throw new MachineError("protocol", "task/plan", "unknown_capability");
          const request = Object.freeze({ capability, ...snapshot({ inputs: input.inputs, options: input.options }) }) as PlanInput;
          const analysis = capability.capability_id === bound ? latestAnalysis : undefined;
          if (capability.capability_id === bound) {
            const bindings = request.options.resource_bindings as JsonObject | undefined;
            requireAnalysis(!!analysis && bindings?.analysis_sha256 === analysis.digest &&
              equal(request.inputs.find(item => item.role === "source"), analysis.source) &&
              equal(sharedOptions(request.options), analysis.options));
          }
          const root = stage.root;
          if (roots.has(root) || stages.has(stage)) throw new MachineError("integrity", "task/plan", "stage_reused");
          roots.add(root);
          stages.add(stage);
          const plan = await rpc.call("task/plan", {
            capability_id: capability.capability_id, inputs: request.inputs, options: request.options,
            output: { staging_root: { kind: "local_path", path: root }, staging_policy: "require_empty" },
          }, capability, async () => {
            await track(() => stage.checkEmpty(signal));
            check();
            if (stage.root !== root) throw new MachineError("integrity", phase, "stage_changed");
          }) as Plan;
          check();
          if (analysis) requireAnalysis(equal(sharedOptions(plan.effective_options), analysis.effective));
          diagnostics([...plan.warnings, ...plan.limitations], request.inputs, undefined, options.sourceLength ?? (() => NaN));
          if (planIds.has(plan.plan_id)) throw new MachineError("protocol", phase, "duplicate_plan");
          planIds.add(plan.plan_id);
          plans.set(plan, { request, stage, root });
          return plan;
        });
      },
      execute(plan, decision, progress) {
        return operation("task/execute", async () => {
          const binding = plans.get(plan);
          if (!binding) throw new MachineError("protocol", phase, "unknown_plan");
          plans.delete(plan);
          if (decision !== "confirmed" && (decision !== "authorized" || plan.requires_confirmation)) {
            throw new MachineError("permission", phase, "confirmation_required");
          }
          const { request, stage, root } = binding;
          const checkRoot = () => {
            check();
            if (stage.root !== root) throw new MachineError("integrity", phase, "stage_changed");
          };
          checkRoot();
          await track(() => options.recheck(request, signal));
          checkRoot();
          await track(() => stage.checkEmpty(signal));
          checkRoot();
          const completed = await rpc.execute(request, plan, server, progress);
          checkRoot();
          const result = await track(() => captureValidated(completed, stage, signal, checkRoot));
          if (plan.capability_id === analyze) {
            latestAnalysis = {
              source: request.inputs.find(item => item.role === "source")!,
              options: request.options, effective: plan.effective_options, digest: result.bundle.artifacts[0]!.sha256,
            };
          }
          return result;
        });
      },
    };
    phase = "work";
    const workMs = remaining();
    try {
      const value = await bounded(() => track(() => work(Object.freeze(session))), workMs, phase, signal);
      check();
      if (busy || callbacks || rpc.progressPending) throw new MachineError("host", phase, "unfinished_operation");
      return value;
    } finally {
      // Revoke in the same turn as the busy check, before awaiting run() can yield to escaped calls.
      revoked = true;
    }
  }

  options.signal.addEventListener("abort", cancel, { once: true });
  let result: T | undefined;
  let close: CloseReport | undefined;
  try {
    if (options.signal.aborted) cancel();
    result = await run();
  } catch (error) {
    fail(fault(error, phase, phase === "startup" || phase === "ready" ? "startup" : "host"));
  } finally {
    phase = "close";
    if (router) {
      const issues: string[] = [];
      if (primary) {
        try {
          await router.settle();
        } catch (error) {
          issues.push(fault(error, "cancel").code);
        }
      }
      const report = await router.transport.close();
      router.dispose();
      close = Object.freeze({ ...report, callbacksPending: callbacks > 0 || router.progressPending,
        issues: Object.freeze([...issues, ...report.issues]) });
    }
    options.signal.removeEventListener("abort", cancel);
  }
  if (primary) {
    throw new MachineError(primary.category, primary.phase, primary.code, primary.retryable, primary.remoteCategory,
      router?.terminal, close, options.signal.aborted, primary.negotiation, primary.segmentEvidence, primary.diagnostics);
  }
  const finished = options.now();
  if (!Number.isFinite(finished) || finished >= options.deadline) {
    throw new MachineError("timeout", "close", "deadline_exceeded", false, undefined, router?.terminal, close);
  }
  return result as T;
}
