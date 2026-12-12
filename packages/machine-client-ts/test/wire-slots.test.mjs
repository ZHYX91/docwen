import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { supportsCapability } from "../dist/index.js";
import { validateRequest, validateResult } from "../dist/wire.js";

const fixture = name => JSON.parse(readFileSync(
  new URL("../../../contracts/fixtures/valid/machine." + name + ".json", import.meta.url)));
const [source] = fixture("source-proofread-capability.response").result.capabilities;
const [pdf] = fixture("capability-list.response").result.capabilities;
const [optimizer] = fixture("optimization-capability.response").result.capabilities;
const [, { result: { capabilities: [resolved] } }, resolvedPlan] = fixture("resolved-numbering.trace");
const [scan] = fixture("task-lifecycle.trace");

function plan(cap, inputs, options = {}) {
  validateRequest({ ...scan, params: { ...scan.params, capability_id: cap.capability_id, inputs, options } }, "2.0", cap);
}
const note = { ...scan.params.inputs[0], logical_path: "note.md", kind: "document", media_type: "text/markdown" };

test("the resolved route cannot be replaced with a similarly named source route", () => {
  plan(source, [note]);
  validateRequest(resolvedPlan, "2.0", resolved);
  const renamed = { ...source, capability_id: resolved.capability_id };
  assert.throws(() => plan(renamed, [note]));
  assert.throws(() => plan(resolved, [note]));
  assert.throws(() => plan(resolved, resolvedPlan.params.inputs.slice(0, 1)));
  const optional = structuredClone(resolved);
  optional.input_shape.slots[1].min_items = 0;
  assert.throws(() => plan(optional, resolvedPlan.params.inputs.slice(0, 1)));
});

for (const { role } of resolvedPlan.params.inputs) {
  test("resolved " + role + " has an independent inclusive 8 MiB limit", () => {
    const request = structuredClone(resolvedPlan);
    const { inputs } = request.params;
    for (const item of inputs) item.size_bytes = 8 * 1024 * 1024;
    validateRequest(request, "2.0", resolved);
    const selected = inputs.find(item => item.role === role);
    selected.size_bytes++;
    assert.throws(() => validateRequest(request, "2.0", resolved));
    selected.size_bytes = 1;
    validateRequest(request, "2.0", resolved);
    selected.size_bytes = 0;
    assert.throws(() => validateRequest(request, "2.0", resolved));
  });
}

test("only the first logical path segment forbids colons, even without a URI scheme", () => {
  plan(source, [{ ...note, logical_path: "dir/2026:note.md" }]);
  for (const logical_path of ["2026:note.md", ":note.md", "文:稿/note.md", "C:/note.md"]) {
    const input = { ...note, logical_path };
    assert.throws(() => plan(source, [input]));
    assert.throws(() => validateRequest({ jsonrpc: "2.0", id: 1, method: "file/inspect", params: { input } }, "2.0"));
  }
});

test("source bindings also validate logical image keys and HTTP address literals", () => {
  const bindings = {
    authored_sha256: note.sha256,
    images: [{ authored_token: "![[img.png]]", logical_path: "dir/2026:img.png" }],
    wiki_links: [{ authored_token: "[[link]]", href: "https://[::1]/" }],
  };
  const request = () => plan(source, [note], { markdown_resource_bindings: bindings });
  request();
  bindings.wiki_links[0].href = "https://[abc]/";
  assert.throws(request);
  bindings.wiki_links = [];
  bindings.images[0].logical_path = "2026:img.png";
  assert.throws(request);
});

test("a known operation cannot gain a role, media type, relaxed bound, or new input kind", () => {
  for (const patch of [
    { kind: "document" }, { role: "bibliography" }, { min_items: 0 }, { max_items: 2 },
    { media_types: ["application/pdf", "text/plain"] }, { media_types: ["text/plain"] },
  ]) {
    const changed = structuredClone(pdf);
    const slot = Object.assign(changed.input_shape.slots[0], patch);
    const item = { ...scan.params.inputs[0], role: slot.role, kind: slot.kind, media_type: slot.media_types[0] };
    assert.throws(() => plan(changed, [item]));
  }
  const invented = structuredClone(pdf);
  invented.input_shape.slots.push(source.input_shape.slots[1]);
  assert.throws(() => plan(invented, scan.params.inputs));
  assert.throws(() => plan({ ...pdf, operation: "inspect" }, scan.params.inputs));
});

test("merge verifies its minimum and the complete advertised media set independent of order", () => {
  const media_types = ["image/tiff", ...source.input_shape.slots[1].media_types];
  const slot = { role: "source", kind: "resource", media_types, min_items: 2 };
  const merge = { ...pdf, operation: "merge", capability_id: "merge.images.to_tiff", options_schema: {},
    input_shape: { slots: [slot], undeclared_roles: "reject" } };
  const images = media_types.map((media_type, i) =>
    ({ ...scan.params.inputs[0], input_id: "image" + i, logical_path: "image" + i, media_type }));
  merge.output_shape = { ...pdf.output_shape, relation_payloads: [] };
  plan(merge, images);
  assert.throws(() => plan(merge, images.slice(0, 1)));
  slot.min_items = 1;
  assert.throws(() => plan(merge, images.slice(0, 1)));
});

test("unknown capabilities do not block known ones or confer new permissions", () => {
  const extra = { ...pdf, capability_id: "convert.future.to_markdown" };
  validateResult("capability/list", { capabilities: [extra, pdf] }, {}, "2.0");
  validateRequest(scan, "2.0", pdf);
  assert.throws(() => plan(extra, scan.params.inputs));
  const input = { ...note, media_type: optimizer.input_shape.slots[0].media_types[0] };
  plan(optimizer, [input]);
  assert.throws(() => plan({ ...optimizer, optimization_id: "other" }, [input]));
  assert.throws(() => plan({ ...optimizer, capability_id: "convert.docx.to_markdown" }, [input]));
});

test("discovery enforces resolved and source slot invariants before route selection", () => {
  const discover = cap => validateResult("capability/list", { capabilities: [cap] }, {}, "2.0");
  assert.throws(() => discover({ ...source, capability_id: resolved.capability_id }));
  for (const key of ["remove_numbering", "add_numbering", "numbering_scheme", "heading_numbering_render_mode"]) {
    const mixed = structuredClone(resolved);
    mixed.options_schema.properties[key] = { type: "boolean" };
    assert.throws(() => discover(mixed));
  }
  for (const mutate of [
    slots => slots.shift(),
    slots => { slots[0].min_items = 0; },
    slots => { slots[1].kind = "document"; },
  ]) {
    const changed = structuredClone(source);
    mutate(changed.input_shape.slots);
    assert.throws(() => discover(changed));
  }
});

test("new subschemas are local to the selected capability", () => {
  for (const future of [
    { oneOf: [{ type: "string" }, { type: "integer" }] },
    { type: ["string", "null"] }, { anyOf: [{ const: 1 }, { const: "a" }] },
    { type: "array", items: { $ref: "#/$defs/entry" }, default: [] },
    { type: "object", properties: { union: { oneOf: [true, false] } }, additionalProperties: false },
    { type: "string", format: "bcp47" },
  ]) {
    const other = structuredClone(source);
    other.options_schema.properties.locale = future;
    validateResult("capability/list", { capabilities: [other, pdf] }, {}, "2.0");
    assert.throws(() => plan(other, [note]));
    validateRequest(scan, "2.0", pdf);
  }
  for (const malformed of [{oneOf: []}, {oneOf: [null]}, {type: "unknown"}, {type: ["string", 2]}]) {
    const other = structuredClone(source);
    other.options_schema.properties.locale = malformed;
    assert.throws(() => validateResult("capability/list", { capabilities: [other] }, {}, "2.0"));
  }
});

test("unrecognized options only block selection when required or supplied", () => {
  const cap = structuredClone(pdf);
  const schema = cap.options_schema;
  schema.properties.new_required = { type: "boolean" };
  schema.required = ["recognize_text"];
  delete schema.properties.recognize_text.default;
  const submit = options => plan(cap, scan.params.inputs, { recognize_text: true, ...options });
  assert.equal(supportsCapability(cap), true);
  submit({});
  assert.throws(() => submit({ new_required: false }));

  schema.required.push("new_required");
  validateResult("capability/list", { capabilities: [cap, source] }, {}, "2.0");
  for (const options of [{}, { new_required: true }, { new_required: false }]) {
    assert.throws(() => submit(options));
  }
  assert.equal(supportsCapability(cap), false);
  assert.equal(supportsCapability(source), true);
});

test("hosts can hide unsupported descriptors before offering a task", () => {
  assert.ok(supportsCapability(source));
  assert.ok(supportsCapability({ ...source, availability: "unavailable" }));
  assert.ok(!supportsCapability({ ...source, capability_id: "convert.future" }));
  assert.ok(!supportsCapability({ ...source, input_shape: resolved.input_shape }));
  const pages = structuredClone(source);
  pages.output_shape.relation_payloads = ["page_resource"];
  assert.ok(!supportsCapability(pages));
  assert.throws(() => plan(pages, [note]));
  const unsupportedDefault = structuredClone(source);
  unsupportedDefault.options_schema.properties.locale.default = "zh_CN";
  assert.ok(!supportsCapability(unsupportedDefault));
  const future = structuredClone(source);
  future.options_schema.properties.newOption = { oneOf: [{ type: "string" }, { type: "integer" }] };
  assert.ok(!supportsCapability(future));
});

test("Gongwen is identified by the optimizer resource and document shape, even with an opaque handle", () => {
  for (const media_type of [optimizer.input_shape.slots[0].media_types[0], "application/msword",
    "application/vnd.ms-works", "application/rtf", "application/vnd.oasis.opendocument.text"]) {
    const cap = structuredClone(optimizer);
    cap.capability_id = "opaque.optimizer";
    cap.input_shape.slots[0].media_types = [media_type];
    validateResult("capability/list", { capabilities: [cap] }, {}, "2.0");
    assert.ok(supportsCapability(cap));
    const inputs = [{ ...note, media_type }];
    const options = { recognize_text: true };
    plan(cap, inputs, options);
    const params = { ...scan.params, capability_id: cap.capability_id, inputs, options };
    const result = {
      capability_id: cap.capability_id, plan_id: "opaque.plan", requires_confirmation: false,
      warnings: [], limitations: [], output_shape: cap.output_shape,
      effective_options: { ...options, preserve_resources: true },
    };
    validateResult("task/plan", result, params, "2.0", cap);
    assert.throws(() => validateResult("task/plan", { ...result, capability_id: optimizer.capability_id }, params, "2.0", cap));
    cap.options_schema.properties.image_link_style = { type: "string", default: "markdown_embed" };
    cap.options_schema.properties.ocr_placement = { type: "string" };
    plan(cap, inputs);
    assert.throws(() => plan(cap, inputs, { ocr_placement: "image_md" }));
    cap.options_schema.properties.image_link_style.default = "wiki_embed";
    assert.throws(() => plan(cap, inputs));
  }
});

test("opaque handles cannot authorize unknown optimizers, media, or outputs", () => {
  for (const mutate of [
    cap => { delete cap.optimization_id; },
    cap => { cap.optimization_id = "unregistered"; },
    cap => { cap.operation = "convert"; },
    cap => { cap.input_shape.slots[0].media_types = ["application/pdf"]; },
    cap => { cap.input_shape.slots[0].kind = "resource"; },
    cap => { cap.input_shape.slots[0].min_items = 0; },
    cap => { cap.input_shape.slots[0].max_items = 2; },
    cap => { cap.output_media_types = ["text/html"]; },
    cap => { cap.output_media_types.push("text/html"); },
    cap => { cap.output_shape.relation_types.push("derived_from"); },
    cap => { cap.output_shape.cardinality = "one"; },
  ]) {
    const cap = structuredClone(optimizer);
    cap.capability_id = "opaque.optimizer";
    mutate(cap);
    assert.equal(supportsCapability(cap), false);
    const slot = cap.input_shape.slots[0];
    assert.throws(() => plan(cap, [{ ...note, kind: slot.kind, media_type: slot.media_types[0] }]));
  }
});
