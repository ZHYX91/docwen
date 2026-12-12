import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import test from "node:test";
import { capture, diagnostics } from "../dist/bundle.js";
import { validateGraph } from "../dist/bundle-graph.js";

const contract = path => JSON.parse(readFileSync(new URL("../../../contracts/" + path, import.meta.url), "utf8"));
const limits = { artifacts: 64, entries: 64, relations: 100, artifactBytes: 1 << 20, totalBytes: 1 << 24 };
const fixtures = contract("conformance-manifest.json").fixtures.filter(row => row.document_type === "bundle");
assert.ok(fixtures.some(row => row.expect === "valid"));
assert.ok(fixtures.some(row => row.expect === "invalid_schema"));
assert.ok(fixtures.some(row => row.expect === "invalid_semantic"));

for (const { path, expect } of fixtures) {
  test(expect + " " + path, () => {
    const value = contract(path);
    if (expect === "valid") assert.equal(validateGraph(value, limits), value);
    else assert.throws(() => validateGraph(value, limits), { code: "invalid_bundle", validation: expect });
  });
}

function scenario(physical = false) {
  const bundle = contract(physical ? "fixtures/valid/artifact-bundle.ocr.json" : "fixtures/valid/artifact-bundle.image-md.json");
  const bytes = new Map();
  for (const artifact of bundle.artifacts) {
    const data = Buffer.from(artifact.size_bytes ? artifact.artifact_id : "");
    artifact.size_bytes = data.length;
    artifact.sha256 = createHash("sha256").update(data).digest("hex");
    bytes.set(artifact.locator, data);
  }
  const completed = {
    task_id: bundle.task_id, sequence: 1, bundle,
    diagnostics: physical ? [{ severity: "warning", code: "resource_page_unresolved", message: "No page",
      artifact_id: "resource.unresolved.5" }] : [],
    metrics: { duration_ms: 5, input_bytes: 17, output_bytes: [...bytes.values()].reduce((n, b) => n + b.length, 0) },
  };
  const calls = [];
  const controller = new AbortController();
  const capability_id = physical ? "convert.pdf.to_markdown" : "convert.png.to_ocr_markdown";
  const output_shape = {
    cardinality: "many", artifact_kinds: ["document", "fragment", "resource"], atomic_bundle: true,
    relation_types: physical ? ["fragment_of", "resource_of"] : ["fragment_of", "resource_of", "derived_from"],
    ...(physical ? { relation_payloads: ["page_fragment", "page_resource"] } : {}),
  };
  const context = {
    server: { name: "DocWen", version: bundle.producer.product_version },
    taskId: bundle.task_id, limits: { ...limits }, signal: controller.signal,
    plan: { capability_id, output_shape, effective_options: { recognize_text: true } },
    request: { inputs: [], capability: { capability_id, output_shape, output_media_types: ["text/markdown"] } },
    stage: {
      root: "/private",
      async capture(locator, maxBytes, signal) {
        calls.push(locator);
        assert.equal(signal, controller.signal);
        const data = bytes.get(locator);
        assert.equal(data.length, maxBytes);
        return { identity: locator, bytes: data.length, sha256: createHash("sha256").update(data).digest("hex"),
          handle: Buffer.from(data) };
      },
    },
  };
  return { completed, context, calls, controller, bundle };
}

test("capture authenticates every private copy including empty OCR pages", async () => {
  const { completed, context, calls, bundle } = scenario(true);
  const result = await capture(completed, context);
  assert.deepEqual(calls, bundle.artifacts.map(a => a.locator));
  assert.equal(result.captures.size, bundle.artifacts.length);
  assert.equal(result.captures.get("fragment.page.2").bytes, 0);
  assert.deepEqual(result.diagnostics, completed.diagnostics);
});

test("malformed or unexpected results are rejected before opening any files", async () => {
  for (const mutate of [
    ({ context }) => context.server.version = "wrong",
    ({ context }) => context.taskId = "wrong",
    ({ bundle }) => bundle.task_id = "wrong",
    ({ bundle }) => bundle.artifacts.at(-1).locator = "dir/../file",
    ({ bundle }) => bundle.artifacts.at(-1).logical_path = bundle.artifacts[0].logical_path,
    ({ bundle }) => bundle.artifacts.at(-1).suggested_name = "a/b",
    ({ bundle }) => bundle.artifacts.at(-1).size_bytes = -1,
    ({ bundle }) => bundle.artifacts.at(-1).sha256 = "a".repeat(63),
    ({ bundle }) => bundle.entries[0].preferred = false,
    ({ completed }) => completed.metrics.output_bytes = 0.5,
    ({ completed }) => completed.diagnostics = [],
    ({ completed }) => completed.diagnostics.push(completed.diagnostics[0]),
    ({ completed }) => completed.diagnostics[0].artifact_id = "missing",
    ({ context }) => context.plan.output_shape.relation_payloads = [],
    ({ context }) => context.plan.output_shape.relation_types = [],
    ({ context }) => context.plan.output_shape.artifact_kinds = ["document"],
    ({ context }) => context.plan.output_shape.cardinality = "one",
    ({ context }) => context.plan.effective_options.recognize_text = false,
    ({ context }) => context.plan.effective_options.preserve_resources = false,
  ]) {
    const state = scenario(true);
    mutate(state);
    await assert.rejects(capture(state.completed, state.context), err =>
      ["invalid_diagnostic", "invalid_bundle"].includes(err.code), String(mutate));
    assert.deepEqual(state.calls, []);
  }
});

test("each host budget accepts its exact bound and rejects one less", async () => {
  const { bundle, completed, context, calls } = scenario();
  context.limits = {
    artifacts: bundle.artifacts.length, entries: bundle.entries.length, relations: bundle.relations.length,
    artifactBytes: Math.max(...bundle.artifacts.map(a => a.size_bytes)), totalBytes: completed.metrics.output_bytes,
  };
  await capture(completed, context);
  calls.length = 0;
  for (const key of Object.keys(context.limits)) {
    const smaller = { ...context.limits, [key]: context.limits[key] - 1 };
    await assert.rejects(capture(completed, { ...context, limits: smaller }), { code: "bundle_limit" });
    assert.deepEqual(calls, []);
  }
});

test("host changes, duplicate identities or handles, mismatched private copies and late cancellation fail", async () => {
  const handle = {};
  for (const change of [
    copy => copy.identity = "alias",
    copy => copy.handle = handle,
    copy => copy.bytes++,
    copy => copy.sha256 = "0".repeat(64),
    (_, state) => state.context.stage.root = "/other",
    (_, state) => state.controller.abort(),
  ]) {
    const state = scenario();
    const original = state.context.stage.capture;
    state.context.stage.capture = async (...args) => {
      const copy = await original(...args);
      change(copy, state);
      return copy;
    };
    await assert.rejects(capture(state.completed, state.context), err =>
      err.name === "AbortError" || err.code === "invalid_bundle");
    assert.ok(state.calls.length > 0 && state.calls.length <= 2);
  }
});

test("source diagnostics use authenticated Unicode scalar ranges and atomic ordered edits", () => {
  const input = { input_id: "s", sha256: "a".repeat(64), size_bytes: 6 };
  const diagnostic = {
    code: "warning", severity: "warning", message: "Check", evidence_schema: "docwen.machine.diagnostic_evidence.v1",
    source: { input_id: "s", sha256: input.sha256, encoding: "utf-8", coordinate_system: "unicode_code_point",
      offset_base: 0, range_end: "exclusive" },
    range: { start: 0, end: 1 }, related_ranges: [{ start: 1, end: 2 }],
    fixes: [{ fix_id: "a", edits: [
      { range: { start: 0, end: 2 }, replacement: "" }, { range: { start: 3, end: 3 }, replacement: "!" },
    ] }],
  };
  const validate = item => diagnostics([item], [input], new Set(["a"]), () => [..."A😀B"].length);
  assert.deepEqual(validate(diagnostic), [diagnostic]);
  for (const mutate of [
    d => d.range.end = 0, d => d.range.end = 4, d => d.source.sha256 = "b".repeat(64),
    d => d.source.input_id = "other", d => d.artifact_id = "a", d => d.source.extra = true,
    d => d.fixes[0].edits.reverse(), d => d.fixes[0].edits[1].range.start = 1,
    d => d.fixes[0].edits[1].replacement = "😀".repeat(4097),
    d => d.related_ranges = Array(17).fill(d.range),
  ]) {
    const copy = structuredClone(diagnostic);
    mutate(copy);
    assert.throws(() => validate(copy), { code: "invalid_diagnostic" });
  }
});

test("peer PDFs retain their ordinals without an implicit preferred entry", async () => {
  const { context, completed } = scenario();
  const pdf = contract("fixtures/valid/artifact-bundle.pdf-split.json");
  context.taskId = completed.task_id = pdf.task_id;
  completed.bundle = pdf;
  context.plan.capability_id = context.request.capability.capability_id = "split.pdf.every_page";
  context.request.capability.output_media_types = ["application/pdf"];
  context.plan.output_shape.artifact_kinds = ["document"];
  context.plan.output_shape.relation_types = [];
  const files = new Map();
  for (const item of pdf.artifacts) {
    const data = Buffer.from(item.artifact_id);
    item.sha256 = createHash("sha256").update(data).digest("hex");
    item.size_bytes = data.length;
    files.set(item.locator, { bytes: data.length, sha256: item.sha256, identity: item.locator, handle: data });
  }
  context.stage.capture = async locator => files.get(locator);
  pdf.entries.reverse();
  const result = await capture(completed, context);
  assert.deepEqual(result.bundle.entries.map(e => [e.ordinal, e.preferred]), [[1, false], [0, false]]);
});

test("DOCX recognition and image OCR cannot invent unauthorized sidecars", async () => {
  const { context, completed, bundle, calls } = scenario();
  bundle.relations = bundle.relations.filter(item => item.type !== "derived_from");
  const resource = bundle.relations.find(item => item.type === "resource_of");
  resource.role = "image";
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  context.plan.capability_id = context.request.capability.capability_id = "convert.docx.to_markdown";
  context.plan.output_shape.relation_types = ["resource_of", "fragment_of"];
  const options = context.plan.effective_options;
  options.ocr_placement = "main_md";
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  options.ocr_placement = "image_md";
  options.preserve_resources = false;
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  assert.deepEqual(calls, []);
  options.preserve_resources = true;
  assert.equal((await capture(completed, context)).captures.size, 3);
});

test("verified source lengths are required before accepting diagnostic evidence", async () => {
  const { context, completed, calls } = scenario();
  const input = { input_id: "article", sha256: "b".repeat(64), size_bytes: 5 };
  context.request.inputs = [input];
  completed.diagnostics.push({
    severity: "info", code: "example", message: "Example",
    evidence_schema: "docwen.machine.diagnostic_evidence.v1",
    source: { input_id: input.input_id, sha256: input.sha256, encoding: "utf-8",
      coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive" },
    range: { start: 0, end: 3 },
  });
  await assert.rejects(capture(completed, context), { code: "invalid_diagnostic" });
  context.sourceLength = () => 2;
  await assert.rejects(capture(completed, context), { code: "invalid_diagnostic" });
  assert.deepEqual(calls, []);
  completed.diagnostics[0].range.end = 2;
  assert.equal((await capture(completed, context)).diagnostics.length, 1);
});
