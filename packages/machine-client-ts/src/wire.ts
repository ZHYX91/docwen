// MIT © 2026 ZhengYX. Consolidates Machine checks from DocWen Assistant,
// DocWen for OpenClaw and DocWen for DeepSeek Harness.
import { diagnostics } from "./bundle.js";
import type { Capability, JsonObject, Progress, View } from "./types.js";
import { capability, input, locator, resourceList, resources, validateInputs } from "./wire-catalog.js";
import { validateBindings } from "./wire-bindings.js";
import { validateOptions } from "./wire-options.js";
import { array, check, distinct, enumeration, equal, identifier, object, strings, text, uint } from "./wire-values.js";

const methods = ["initialize", "capability/list", "health/check", "file/inspect", "resource/list",
  "gui/status", "gui/activate", "gui/open", "task/plan", "task/execute", "task/cancel"];

function requestId(value: unknown): number | string {
  if (typeof value === "string") return text(value, 1, 128);
  check(typeof value === "number" && Number.isSafeInteger(value));
  return value;
}

function protocol(value: unknown, view?: View): void {
  const version = object(value, "name major minor");
  text(version.name, 1, 128);
  uint(version.major);
  uint(version.minor);
  if (view !== undefined) check(version.name === "docwen.machine" && version.major === 2 &&
    version.minor === (view === "2.0" ? 0 : 1));
}

function peer(value: unknown, server: boolean): void {
  const identity = object(value, "name version");
  const name = text(identity.name, 1, 128);
  const version = text(identity.version, 1, 64);
  if (server) check(name === "DocWen" && version.trim().length > 0);
}

function features(value: unknown): void {
  const flags = object(value, "progress cancellation");
  check(flags.progress === true && flags.cancellation === true);
}

export function validateRequest(value: unknown, view: View, selected?: Capability): void {
  const request = object(value, "jsonrpc id method params");
  check(request.jsonrpc === "2.0" && (view === "2.0" || view === "2.1"));
  requestId(request.id);
  const params = object(request.params);
  switch (request.method) {
    case "initialize":
      object(params, "protocol client features");
      protocol(params.protocol, view);
      peer(params.client, false);
      features(params.features);
      return;
    case "capability/list":
    case "health/check":
      object(params, "");
      return;
    case "resource/list":
      object(params, "kind", "target locale");
      enumeration(params.kind, resources);
      if (params.target !== undefined) text(params.target);
      if (params.locale !== undefined) text(params.locale, 2, 32);
      return;
    case "file/inspect":
      object(params, "input");
      input(params.input);
      return;
    case "task/plan": {
      object(params, "capability_id inputs output options");
      const cap = capability(selected, view);
      check(params.capability_id === cap.capability_id);
      const output = object(params.output, "staging_root staging_policy");
      locator(output.staging_root);
      check(output.staging_policy === "require_empty");
      const inputs = validateInputs(params.inputs, cap);
      const options = object(params.options);
      validateOptions(cap, options);
      validateBindings(cap.capability_id, options, inputs);
      return;
    }
    case "task/execute":
      identifier(object(params, "plan_id").plan_id);
      return;
    case "task/cancel":
      identifier(object(params, "task_id").task_id);
      return;
    default:
      check(false);
  }
}

export function validateResult(method: string, result: JsonObject, params: JsonObject, view: View, selected?: Capability): void {
  check(view === "2.0" || view === "2.1");
  switch (method) {
    case "initialize":
      object(result, "protocol server features methods artifact_bundle_schema max_concurrent_tasks");
      protocol(result.protocol, view);
      peer(result.server, true);
      features(result.features);
      check(equal(result.methods, methods) && result.artifact_bundle_schema === "docwen.artifact_bundle.v3" &&
        result.max_concurrent_tasks === 1);
      return;
    case "capability/list":
      object(result, "capabilities");
      distinct(array(result.capabilities).map(item => capability(item, view).capability_id));
      return;
    case "resource/list":
      resourceList(result, params);
      return;
    case "health/check": {
      object(result, "all_ok checks");
      let ok = true;
      distinct(array(result.checks).map(value => {
        const item = object(value, "id kind label status reason");
        text(item.label);
        text(item.kind);
        if (enumeration(item.status, "ok fail") === "fail") ok = false;
        check(item.reason === null || typeof item.reason === "string");
        return identifier(item.id);
      }));
      check(ok === result.all_ok);
      return;
    }
    case "file/inspect": {
      object(result, "file_path size_bytes content_sha256 decision supported_actions declared_format detected_format warning_code reason_code workflow_category");
      const original = input(params.input);
      check(result.content_sha256 === original.sha256 && result.size_bytes === original.size_bytes);
      text(result.file_path);
      text(result.decision);
      text(result.workflow_category);
      strings(result.supported_actions);
      for (const key of ["declared_format", "detected_format", "warning_code", "reason_code"]) text(result[key], 0);
      return;
    }
    case "task/plan": {
      object(result, "plan_id capability_id effective_options output_shape warnings limitations requires_confirmation");
      identifier(result.plan_id);
      check(selected && selected.capability_id === params.capability_id && result.capability_id === selected.capability_id &&
        equal(result.output_shape, selected.output_shape) && typeof result.requires_confirmation === "boolean");
      validateOptions(selected, object(params.options), object(result.effective_options));
      const inputs = array(params.inputs).map(input);
      diagnostics(result.warnings, inputs);
      diagnostics(result.limitations, inputs);
      return;
    }
    case "task/execute":
      object(result, "task_id state");
      identifier(result.task_id);
      check(result.state === "accepted");
      return;
    case "task/cancel":
      object(result, "task_id state");
      check(identifier(result.task_id) === params.task_id);
      enumeration(result.state, "cancellation_requested already_terminal not_found");
      return;
    default:
      check(false);
  }
}

export type WireError = { readonly code: number; readonly message: string; readonly data?: JsonObject };
type Message =
  | { id: string | number; result: JsonObject }
  | { id: string | number; error: WireError }
  | { method: "task/progress" | "task/completed" | "task/cancelled" | "task/failed"; params: JsonObject };

function taskError(value: unknown): void {
  const error = object(value, "category code message retryable", "details");
  enumeration(error.category, "invalid_request unsupported unavailable dependency security conflict timeout resource_exhausted conversion_failed internal");
  identifier(error.code);
  text(error.message, 1, 4096);
  check(typeof error.retryable === "boolean");
  if (error.details !== undefined) object(error.details);
}

function rpcError(value: unknown): WireError {
  const error = object(value, "code message", "data");
  check(typeof error.code === "number" && [-32700,-32600,-32601,-32602,-32603].includes(error.code));
  text(error.message, 1, 4096);
  if (error.data !== undefined) {
    const data = object(error.data);
    if (data.task_error !== undefined) taskError(data.task_error);
    if (data.code === "incompatible_protocol") {
      object(data, "code phase server received_protocol supported_protocol");
      check(error.code === -32602 && data.phase === "initialize");
      peer(data.server, true);
      protocol(data.received_protocol);
      protocol(data.supported_protocol);
    }
  }
  return error as WireError;
}

export function validateProgress(value: unknown): Progress {
  const params = object(value, "task_id sequence phase completed total unit", "message");
  identifier(params.task_id);
  uint(params.sequence, 1);
  check(params.phase === "conversion" && params.unit === "percent" && params.total === 100 && uint(params.completed) <= 100);
  if (params.message !== undefined) text(params.message, 1, 31);
  return params as Progress;
}

/** Only routed replies can be interpreted as method-specific results. */
export function validateMessage(value: unknown): Message {
  const message = object(value);
  check(message.jsonrpc === "2.0");
  if (Object.hasOwn(message, "id")) {
    const id = requestId(message.id);
    if (Object.hasOwn(message, "error")) {
      object(message, "jsonrpc id error");
      return { id, error: rpcError(message.error) };
    }
    object(message, "jsonrpc id result");
    return { id, result: object(message.result) };
  }
  object(message, "jsonrpc method params");
  const params = object(message.params);
  const method = message.method;
  if (method === "task/progress") {
    validateProgress(params);
    return { method, params };
  }
  identifier(params.task_id);
  uint(params.sequence, 1);
  if (method === "task/completed") {
    object(params, "task_id sequence diagnostics metrics bundle");
    // Capture binds diagnostics and byte counts to the actual verified graph.
    object(params.bundle);
    array(params.diagnostics);
    const metrics = object(params.metrics, "duration_ms input_bytes output_bytes");
    for (const count of Object.values(metrics)) uint(count);
  } else {
    check(method === "task/failed" || method === "task/cancelled");
    diagnostics(params.diagnostics);
    if (method === "task/failed") {
      object(params, "task_id sequence diagnostics error");
      taskError(params.error);
    } else {
      object(params, "task_id sequence diagnostics reason");
      text(params.reason, 1, 4096);
    }
  }
  return { method, params };
}
