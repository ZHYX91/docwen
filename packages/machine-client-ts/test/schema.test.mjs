import { decodeFrames } from "../dist/frames.js";
import assert from "node:assert/strict";
import test from "node:test";
import { validateMessage, validateRequest, validateResult } from "../dist/wire.js";
import { checkSchema, manifest, matches, readContract, resolve, schemas } from "../tools/schema.mjs";

const { machine } = schemas;

test("Core schema fixtures separate structural and semantic failures", () => {
  const seen = new Set();
  for (const { path, schema, document_type, expect } of manifest.fixtures) {
    if (!Object.hasOwn(schemas, schema) || document_type === "framing") continue;
    assert(["message", "trace", "bundle", "proofread_report", "markdown_resource_requests", "markdown_resource_bindings"].includes(document_type), path);
    assert(["valid", "invalid_schema", "invalid_semantic"].includes(expect), path);
    const data = readContract(path);
    const values = document_type === "trace" ? data : [data];
    assert(Array.isArray(values) && values.length, path);
    assert.equal(values.every(value => matches(schemas[schema], value)), expect !== "invalid_schema", path);
    seen.add(document_type + "/" + expect);
  }
  for (const kind of ["message", "trace", "bundle", "proofread_report", "markdown_resource_requests", "markdown_resource_bindings"]) {
    for (const expect of ["valid", "invalid_schema"]) assert(seen.has(kind + "/" + expect));
  }
});

test("schema changes require review even when erased from declarations", () => {
  for (const change of [
    defs => { defs.inputHandle.additionalProperties = true; },
    defs => { defs.inputHandle.required.pop(); },
    defs => { defs.inputHandle.properties.future = { type: "string" }; },
    defs => { defs.inputHandle.properties.kind.enum.push("future"); },
    defs => { defs.identifier.maxLength++; },
    defs => { defs.diagnostic.allOf = []; },
    defs => { defs.capability.unevaluatedProperties = false; },
  ]) {
    const candidate = structuredClone(machine);
    change(candidate.$defs);
    assert.throws(() => checkSchema("machine", candidate), /Review schema change/);
  }
  for (const ref of ["https://example.invalid/schema", "#/$defs/absent", "#/$defs/constructor", "#/properties"]) {
    assert.throws(() => resolve(machine, ref));
  }
});

test("GUI requests belong to the protocol but stay outside the public client", () => {
  for (const action of ["open", "activate", "status"]) {
    const method = "gui/" + action;
    const params = { timeout_seconds: 1800 };
    const message = { jsonrpc: "2.0", id: 0, method, params };
    const response = { jsonrpc: "2.0", id: 0, result: { action, accepted: true } };
    assert(matches(machine, message));
    assert(matches(machine, response));
    assert.throws(() => validateRequest(message, "2.1"));
    assert.throws(() => validateResult(method, response.result, params, "2.1"));
    params.timeout_seconds++;
    assert(!matches(machine, message));
  }
});

test("schema and wire guards count code points and reject partial evidence", () => {
  const progress = { jsonrpc: "2.0", method: "task/progress", params: {
    task_id: "t1", sequence: 1, phase: "conversion", unit: "percent", total: 100, completed: 0,
    message: "😀".repeat(31),
  } };
  assert(matches(machine, progress));
  validateMessage(progress);
  progress.params.message += "a";
  assert(!matches(machine, progress));
  assert.throws(() => validateMessage(progress));

  const failed = readContract("fixtures/invalid/machine.partial-diagnostic-evidence.json");
  const diagnostic = failed.params.diagnostics[0];
  const range = { start: 0, end: 1 };
  for (const partial of [{}, { range }, { related_ranges: [range] }, { fixes: [] }]) {
    failed.params.diagnostics = [{ ...diagnostic, ...partial }];
    assert(!matches(machine, failed));
    assert.throws(() => validateMessage(failed));
  }
});

test("the resource guard also binds non-template items to the requested kind", () => {
  const result = { kind: "formats", resources: [{ id: "s", name: "S", description: "" }] };
  assert(matches(machine, { jsonrpc: "2.0", id: 1, result }));
  assert.throws(() => validateResult("resource/list", result, { kind: "formats" }, "2.0"));
});

test("all manifest framing vectors use the public incremental decoder", async () => {
  const vectors = manifest.fixtures.filter(item => item.document_type === "framing");
  assert.ok(vectors.length >= 5);
  for (const { path, expect, error_code } of vectors) {
    const { chunks, expected_messages } = readContract(path);
    const read = async () => {
      const source = (async function* () {
        for (const chunk of chunks) yield Buffer.from(chunk);
      })();
      return Array.fromAsync(decodeFrames(source));
    };
    if (expect === "valid") assert.deepEqual(JSON.parse(JSON.stringify(await read())), expected_messages);
    else await assert.rejects(read(), { code: error_code });
  }
});

test("proofreading counts must satisfy the schema for additional properties", () => {
  const report = readContract("fixtures/valid/proofread-report.empty.json");
  report.summary.typo = "wrong";
  assert.equal(matches(schemas.proofread_report, report), false);
});

for (const name of ["task-failed", "task-cancelled"]) {
  test(name + " requires source evidence for reserved Markdown diagnostics", () => {
    const trace = readContract("fixtures/valid/machine." + name + ".trace.json");
    const terminal = trace.find(frame => ["task/completed", "task/failed", "task/cancelled"].includes(frame.method));
    const note = { code: "docwen.diagnostic", severity: "error", message: "check" };
    terminal.params.diagnostics = [note];
    validateMessage(terminal);
    for (const suffix of ["anchor.dangling", "unknown"]) {
      note.code = "docwen.markdown." + suffix;
      assert.throws(() => validateMessage(terminal));
    }
  });
}
