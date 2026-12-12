import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { validateMessage, validateRequest, validateResult } from "../dist/wire.js";

function fixture(name, group = "valid") {
  const path = "../../../contracts/fixtures/" + group + "/machine." + name + ".json";
  return JSON.parse(readFileSync(new URL(path, import.meta.url)));
}
const invalid = name => fixture(name, "invalid");
const catalog = fixture("capability-list.response").result;
const [pdf] = catalog.capabilities;
const [plan, planned] = fixture("task-lifecycle.trace");
const request = (method, params) => ({ jsonrpc: "2.0", method, params, id: 3 });

test("both protocol views require exact negotiation and a complete method list", () => {
  const hello = fixture("initialize.response").result;
  for (const view of ["2.0", "2.1"]) {
    const init = fixture(view === "2.0" ? "initialize.request" : "initialize.v2-1.request");
    validateRequest(init, view);
    const response = { ...hello, protocol: init.params.protocol };
    validateResult("initialize", response, init.params, view);
    for (const patch of [
      { protocol: { ...init.params.protocol, minor: view === "2.1" ? 0 : 1 } },
      { server: { name: "other", version: "1" } }, { server: { name: "DocWen", version: " " } },
      { features: { progress: true, cancellation: false } }, { methods: hello.methods.slice(1) },
      { max_concurrent_tasks: 2 }, { artifact_bundle_schema: "other" }, { unexpected: null },
    ]) assert.throws(() => validateResult("initialize", { ...response, ...patch }, init.params, view));
  }
  for (const name of ["initialize.future-minor", "initialize.legacy-major", "unknown-method"]) {
    assert.throws(() => validateRequest(invalid(name), "2.1"));
  }
  assert.throws(() => validateRequest(request("gui/status", {}), "2.0"));
});

for (const name of ["task-lifecycle", "task-cancelled", "task-failed", "resolved-numbering", "v4-diagnostic-evidence"]) {
  test("Core valid trace " + name, () => {
    let selected = pdf;
    const requests = new Map();
    for (const message of fixture(name + ".trace")) {
      if ("method" in message && "id" in message) {
        validateRequest(message, "2.0", selected);
        requests.set(message.id, message);
      } else {
        const parsed = validateMessage(message);
        if ("result" in parsed) {
          const { method, params } = requests.get(parsed.id);
          validateResult(method, parsed.result, params, "2.0", selected);
          if (method === "capability/list") selected = parsed.result.capabilities[0];
        }
      }
    }
  });
}

test("catalog and planning reject mismatched input roles, cardinality, paths and identifiers", () => {
  for (const name of ["capability-list", "optimization-capability", "source-proofread-capability"]) {
    validateResult("capability/list", fixture(name + ".response").result, {}, "2.0");
  }
  for (const name of ["input-slot-cardinality-mismatch", "input-slot-kind-mismatch", "input-slot-media-type-mismatch",
    "duplicate-input-logical-path", "invalid-input-logical-path", "undeclared-input-role"]) {
    const [, discovery, task] = invalid(name + ".trace");
    validateResult("capability/list", discovery.result, {}, "2.0");
    assert.throws(() => validateRequest(task, "2.0", discovery.result.capabilities[0]), name);
  }
  assert.throws(() => validateResult("capability/list", invalid("optimization-on-conversion.response").result, {}, "2.0"));
  assert.throws(() => validateResult("capability/list", { capabilities: [pdf, pdf] }, {}, "2.0"));
  assert.throws(() => validateRequest(plan, "2.0", { ...pdf, availability: "unavailable" }));
});

test("only declared options pass and the plan cannot silently change an explicit value or output", () => {
  for (const options of [{ render_dpi: 71 }, { render_dpi: 601 }, { render_dpi: 100.5 },
    { image_mode: "base64" }, { preserve_resources: 0 }, { constructor: "x" }, { resource_bindings: {} }]) {
    assert.throws(() => validateRequest(request("task/plan", { ...plan.params, options }), "2.0", pdf));
  }
  for (const patch of [
    { effective_options: { ...planned.result.effective_options, recognize_text: false } },
    { output_shape: { ...pdf.output_shape, cardinality: "one" } }, { capability_id: "other" },
  ]) assert.throws(() => validateResult("task/plan", { ...planned.result, ...patch }, plan.params, "2.0", pdf));
  const malicious = structuredClone(catalog);
  malicious.capabilities[0].options_schema.properties.ocr_language.pattern = "(a+)+";
  validateResult("capability/list", malicious, {}, "2.0");
  assert.throws(() => validateRequest(plan, "2.0", malicious.capabilities[0]));
});

test("template identity and order, health consistency and inspect content binding", () => {
  const params = { kind: "templates", target: "docx" };
  const result = fixture("templates.response").result;
  validateResult("resource/list", result, params, "2.0");
  assert.equal(result.resources[0].is_default, false);
  assert.equal(result.resources[1].is_default, true);
  for (const name of ["invalid-id", "invalid-is-default", "invalid-origin", "invalid-path", "invalid-target",
    "missing-is-default", "missing-origin"]) {
    assert.throws(() => validateResult("resource/list", invalid("templates." + name).result, params, "2.0"));
  }
  assert.throws(() => validateResult("resource/list", result, { kind: "formats" }, "2.0"));
  const checks = [{ id: "core", kind: "runtime", label: "Core", status: "fail", reason: null }];
  validateResult("health/check", { checks, all_ok: false }, {}, "2.0");
  assert.throws(() => validateResult("health/check", { checks, all_ok: true }, {}, "2.0"));
  const [input] = plan.params.inputs;
  const file = { file_path: input.locator.path, content_sha256: input.sha256, size_bytes: input.size_bytes,
    decision: "ok", supported_actions: ["convert"], declared_format: "", detected_format: "pdf",
    reason_code: "", warning_code: "", workflow_category: "layout" };
  validateRequest(request("file/inspect", { input }), "2.0");
  validateResult("file/inspect", file, { input }, "2.0");
  assert.throws(() => validateResult("file/inspect", { ...file, size_bytes: 0 }, { input }, "2.0"));
});

test("reject malformed notifications and ambiguous or unroutable responses", () => {
  for (const name of ["completed-without-bundle", "partial-diagnostic-evidence"]) {
    assert.throws(() => validateMessage(invalid(name)));
  }
  assert.throws(() => validateMessage(invalid("invalid-progress.trace").at(-1)));
  const data = { code: "incompatible_protocol", phase: "initialize", server: {name: "DocWen", version: "0.24.2"},
    received_protocol: { name: "docwen.machine", major: 2, minor: 1 },
    supported_protocol: { name: "docwen.machine", major: 2, minor: 0 } };
  const message = { jsonrpc: "2.0", id: "1", error: { code: -32602, message: "Unsupported", data } };
  assert.deepEqual(validateMessage(message).error.data, data);
  for (const patch of [{ id: null }, { result: {} }, { id: Number.MAX_SAFE_INTEGER + 1 },
    { error: { ...message.error, code: 42 } }, { error: { ...message.error, data: { ...data, server: null } } },
    { error: { ...message.error, data: { task_error: {} } } }]) {
    assert.throws(() => validateMessage({ ...message, ...patch }));
  }
});

test("fixed server options never become caller permissions", () => {
  const render = { ...pdf, capability_id: "render.pdf.to_png", operation: "render", options_schema: {} };
  render.output_shape = { ...pdf.output_shape, relation_payloads: [] };
  const params = { ...plan.params, capability_id: render.capability_id, options: {} };
  const result = { ...planned.result, output_shape: render.output_shape, capability_id: render.capability_id, effective_options: { render_dpi: 150 } };
  validateRequest(request("task/plan", params), "2.0", render);
  validateResult("task/plan", result, params, "2.0", render);
  assert.throws(() => validateRequest(request("task/plan", { ...params, options: { render_dpi: 150 } }), "2.0", render));
  assert.throws(() => validateResult("task/plan", { ...result, effective_options: { render_dpi: 72 } }, params, "2.0", render));
});

test("resource kind determines the closed item and route shape", () => {
  const named = { id: "default", name: "Default", description: "" };
  const formats = { id: "pdf", category: "layout", available: true, routes: [
    { id: "pdf.md", source: "pdf", target: "md", operation: "conversion", action: null,
      available: true, state: "ready", options: ["recognize_text"] },
  ] };
  for (const [kind, item] of [
    ["formats", formats], ["optimizations", { ...named, scopes: ["document"] }], ["numbering-schemes", named],
  ]) {
    const params = { kind, locale: "zh_CN" };
    validateRequest(request("resource/list", params), "2.0");
    validateResult("resource/list", {kind, resources: [item]}, params, "2.0");
    for (const resources of [[item, item], [{ ...item, path: "/private" }]]) {
      assert.throws(() => validateResult("resource/list", {kind, resources}, params, "2.0"));
    }
  }
});
