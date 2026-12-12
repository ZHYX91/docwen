import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { validateRequest, validateResult } from "../dist/wire.js";

const source = {
  input_id: "note", locator: { kind: "local_path", path: "/sandbox/note.md" },
  role: "source", kind: "document", media_type: "text/markdown", logical_path: "note.md",
  sha256: "a".repeat(64), size_bytes: 8,
};
const linked = {
  ...source, input_id: "image", role: "linked_resource", kind: "resource", media_type: "image/png",
  logical_path: "image.png", locator: { kind: "local_path", path: "/sandbox/image.png" },
};
const dialect = { structural_tables: false, extended_headings: true, typed_endnotes: true, captions_references: false };
const shared = {
  template_name: "template.docx." + "b".repeat(64),
  markdown_extensions: { input: { structural_tables: false } },
  source_segments: [{ id: "s1", range: { start: 0, end: 6 }, sha256: source.sha256 }],
};
const bindings = {
  schema: "docwen.markdown_resource_bindings.v1", analysis_sha256: "c".repeat(64),
  source: { input_id: "note", sha256: source.sha256, encoding: "utf-8", offset_base: 0,
    coordinate_system: "unicode_code_point", range_end: "exclusive" },
  items: [{ id: "r1", input_id: "image" }, { id: "r2", input_id: "image" },
    { id: "r3", status: "literal" }, { id: "r4", href: "obsidian://open?vault=a&file=b" }],
};

// Minimal synthetic 2.1 descriptors until the paired Core capability fixtures ship.
function descriptor(convert) {
  const path = "../../../contracts/fixtures/valid/machine.source-proofread-capability.response.json";
  const [cap] = JSON.parse(readFileSync(new URL(path, import.meta.url))).result.capabilities;
  const props = cap.options_schema.properties;
  delete props.markdown_resource_bindings;
  delete props.proofread;
  const dictionary = additionalProperties => ({ type: "object", additionalProperties });
  const string = {type: "string"};
  const record = properties => ({ type: "object", additionalProperties: false, properties });
  props.markdown_extensions = record({ input: dictionary({type: "boolean"}) });
  props.source_segments = { type: "array", items: record({ id: string, range: dictionary({type: "integer"}), sha256: string }) };
  cap.options_schema.required = Object.keys(shared);
  if (convert) {
    cap.capability_id = "convert.markdown_bound.to_docx";
    cap.input_shape.slots[1].max_items = 255;
    props.resource_bindings = record({
      schema: string, source: record({input_id: string, sha256: string, encoding: string, coordinate_system: string,
        offset_base: {type: "integer"}, range_end: string}),
      analysis_sha256: string, items: {type: "array", items: dictionary(string)},
    });
    cap.options_schema.required.push("resource_bindings");
  } else {
    cap.capability_id = "analyze.markdown_source.resources";
    cap.operation = "inspect";
    cap.input_shape.slots.pop();
    cap.output_media_types = ["application/vnd.docwen.markdown-resource-requests+json"];
  }
  return cap;
}
function plan(cap, options, inputs = [source]) {
  return { jsonrpc: "2.0", id: 1, method: "task/plan", params: {
    capability_id: cap.capability_id, inputs, options,
    output: { staging_root: { kind: "local_path", path: "/sandbox/output" }, staging_policy: "require_empty" },
  }};
}

test("new capabilities stay out of 2.0, check slot identity and retain explicit false", () => {
  const cap = descriptor(false);
  const capabilities = [cap, descriptor(true)];
  validateResult("capability/list", { capabilities }, {}, "2.1");
  assert.throws(() => validateResult("capability/list", { capabilities }, {}, "2.0"));
  const request = plan(cap, shared);
  validateRequest(request, "2.1", cap);
  assert.throws(() => validateRequest(request, "2.0", cap));
  const effective_options = { ...shared, markdown_extensions: { input: dialect }, heading_merge_mode: "punct_required" };
  const result = { plan_id: "p", capability_id: cap.capability_id, output_shape: cap.output_shape, effective_options,
    warnings: [], limitations: [], requires_confirmation: false };
  validateResult("task/plan", result, request.params, "2.1", cap);
  for (const input of [{}, { ...dialect, structural_tables: true }]) {
    const changed = { ...result, effective_options: { ...effective_options, markdown_extensions: { input } } };
    assert.throws(() => validateResult("task/plan", changed, request.params, "2.1", cap));
  }
  cap.input_shape.slots[0].max_items = 2;
  assert.throws(() => validateRequest(request, "2.1", cap));
});

test("2.1 verifies segment gaps, ordered bindings, role references, and full coverage", () => {
  const cap = descriptor(true);
  const submit = (resource_bindings, inputs = [source, linked], options = shared) =>
    validateRequest(plan(cap, { ...options, resource_bindings }, inputs), "2.1", cap);
  submit(bindings);
  submit({ ...bindings, items: [] }, [source]);
  const parts = [{ id: "s1", sha256: "a".repeat(64), range: { start: 0, end: 2 } },
    { id: "s2", sha256: "b".repeat(64), range: { start: 4, end: 6 } }];
  submit(bindings, [source, linked], { ...shared, source_segments: parts });
  parts[1].range.start--;
  assert.throws(() => submit(bindings, [source, linked], { ...shared, source_segments: parts }));
  for (const patch of [
    { items: [] }, { source: { ...bindings.source, input_id: "image" } }, { analysis_sha256: "bad" },
    { items: [{ id: "r2", input_id: "image" }] }, { items: [{ id: "r1", input_id: "note" }] },
    { items: [{ id: "r1", input_id: "image", status: "literal" }] },
    { items: [...bindings.items, { id: "r5", href: "file:///private" }] },
    { items: [...bindings.items, { id: "r5", href: "obsidian://command?run=x" }] },
  ]) assert.throws(() => submit({ ...bindings, ...patch }));
});
