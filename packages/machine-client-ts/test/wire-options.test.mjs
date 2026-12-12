import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { validateRequest, validateResult } from "../dist/wire.js";

function fixture(name) {
  return JSON.parse(readFileSync(new URL("../../../contracts/fixtures/valid/machine." + name + ".json", import.meta.url)));
}
const [pdf] = fixture("capability-list.response").result.capabilities;
const [scan, scanned] = fixture("task-lifecycle.trace");
const [source] = fixture("source-proofread-capability.response").result.capabilities;
const validate = {
  ...source, operation: "validate", capability_id: "validate.docx",
  input_shape: { slots: [{ ...source.input_shape.slots[0], media_types: source.output_media_types }], undeclared_roles: "reject" },
  options_schema: source.options_schema.properties.proofread,
};
const off = {
  enable_symbol_pairing: false, enable_symbol_correction: false, enable_typos_rule: false, enable_sensitive_word: false,
};
const defaults = { heading_merge_mode: "punct_required" };

function plan(cap, options = {}, effective_options) {
  const { capability_id, output_shape } = cap;
  const [{ kind, media_types: [media_type] }] = cap.input_shape.slots;
  const inputs = [{ ...scan.params.inputs[0], kind, media_type }];
  const params = { ...scan.params, capability_id, options, inputs };
  validateRequest({ ...scan, params }, "2.0", cap);
  if (effective_options !== undefined) {
    validateResult("task/plan", { ...scanned.result, capability_id, output_shape, effective_options }, params, "2.0", cap);
  }
}

test("DOCX validation requires a complete nonempty selection and preserves explicit switches", () => {
  const active = { ...off, enable_typos_rule: true };
  plan(validate, {}, active);
  plan(validate, { enable_symbol_pairing: false }, active);
  assert.throws(() => plan(validate, off), { code: "proofread_no_rules_enabled", remoteCategory: "invalid_request" });
  for (const bad of [{}, { enable_typos_rule: true }, off, { ...active, enable_sensitive_word: 0 }]) {
    assert.throws(() => plan(validate, {}, bad));
  }
  assert.throws(() => plan(validate, { enable_typos_rule: false }, active));
});

test("source export keeps sparse options, explicit empty proofreading and four false switches distinct", () => {
  plan(source, {}, defaults);
  for (const options of [{ locale: "zh_CN" }, { proofread: {} }, { proofread: off },
    { proofread: { enable_typos_rule: false } }, { remove_numbering: false }, { numbering_scheme: "gongwen_standard" },
    { markdown_extensions: { input: {} } }]) {
    plan(source, options, { ...defaults, ...options });
    assert.throws(() => plan(source, {}, { ...defaults, ...options }));
    assert.throws(() => plan(source, options, defaults));
  }
  assert.throws(() => plan(source, { proofread: {} }, { ...defaults, proofread: off }));
  assert.throws(() => plan(source, {}, { heading_merge_mode: "always" }));
});

test("unsupported constraints affect selection only, while malformed catalogs still fail discovery", () => {
  const other = structuredClone(source);
  other.options_schema.properties.locale.format = "bcp47";
  const discover = () => validateResult("capability/list", { capabilities: [pdf, other] }, {}, "2.0");
  discover();
  assert.throws(() => plan(other));
  validateRequest(scan, "2.0", pdf);
  validateResult("task/plan", scanned.result, scan.params, "2.0", pdf);
  other.options_schema.additionalProperties = true;
  assert.throws(discover);
  other.options_schema.additionalProperties = false;
  other.options_schema.properties.locale.type = 42;
  assert.throws(discover);
});

test("a peer cannot expand known fields, allowed values or nested permissions", () => {
  const cap = structuredClone(source);
  const properties = cap.options_schema.properties;
  properties.private_path = { type: "string" };
  properties.locale.enum.push("unknown");
  properties.proofread.properties.private_path = { type: "string" };
  properties.markdown_extensions.properties.input.properties.new_feature = { type: "boolean" };
  plan(cap, {}, defaults);
  for (const options of [{ private_path: "unexpected" }, { locale: "unknown" }, { proofread: { private_path: "x" } },
    { markdown_extensions: { input: { new_feature: true } } }]) {
    assert.throws(() => plan(cap, options));
  }
  properties.private_path.default = "server";
  assert.throws(() => plan(cap));
  const render = structuredClone(pdf);
  render.options_schema.properties.render_dpi.maximum = 1200;
  assert.throws(() => plan(render, { render_dpi: 601 }));
});

test("document image OCR placement requires a separate image when requested", () => {
  const cap = {
    ...validate, capability_id: "convert.docx.to_markdown", operation: "convert",
    options_schema: { type: "object", additionalProperties: false, properties: {
      image_mode: { type: "string" }, ocr_placement: { type: "string" },
    } },
  };
  plan(cap, { image_mode: "base64", ocr_placement: "main_md" });
  assert.throws(() => plan(cap, { image_mode: "base64", ocr_placement: "image_md" }));
});

test("remote defaults cannot activate an omitted option or replace a documented fallback", () => {
  for (const [key, value] of Object.entries({ locale: "zh_CN", proofread: {}, remove_numbering: true,
    heading_merge_mode: "always", markdown_extensions: { input: {} } })) {
    const cap = structuredClone(source);
    cap.options_schema.properties[key].default = value;
    assert.throws(() => plan(cap, {}, { ...defaults, [key]: value }));
  }
});

test("Core 0.17.0 through 0.23.1 declare a complete numbering policy on DOCX import", () => {
  const policy = { remove_numbering: true, add_numbering: false, numbering_scheme: "gongwen_standard" };
  const cap = {
    ...validate, capability_id: "convert.docx.to_markdown", operation: "convert",
    options_schema: { type: "object", additionalProperties: false, properties: Object.fromEntries(
      Object.entries(policy).map(([key, value]) => [key, { type: typeof value, default: value }]),
    ) },
  };
  plan(cap, {}, policy);
  plan(cap, { add_numbering: true }, { ...policy, add_numbering: true });
  for (const [key, value] of Object.entries(policy)) {
    const changed = structuredClone(cap);
    const rule = changed.options_schema.properties[key];
    rule.default = typeof value === "boolean" ? !value : "other";
    assert.throws(() => plan(changed));
    delete rule.default;
    assert.throws(() => plan(changed));
  }
  for (const rule of Object.values(cap.options_schema.properties)) delete rule.default;
  plan(cap, {}, {});
  assert.throws(() => plan(cap, {}, policy));
});

for (const [sourceType, media] of [
  ["html", "text/html"], ["enex", "application/x-evernote"],
  ["xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"],
]) {
  test(sourceType + " accepts normalized Base64 placement without weakening explicit choices", () => {
    const cap = {
      ...validate, capability_id: "convert." + sourceType + ".to_markdown", operation: "convert",
      input_shape: { undeclared_roles: "reject", slots: [
        { role: "source", kind: "resource", min_items: 1, max_items: 1, media_types: [media] },
      ] },
      options_schema: { type: "object", additionalProperties: false, properties: {
        image_mode: { type: "string", default: "file" },
        ocr_placement: { type: "string", default: "image_md" },
      } },
    };
    const request = { image_mode: "base64" };
    const current = { ...request, ocr_placement: "main_md" };
    const legacy = { ...request, ocr_placement: "image_md" };
    plan(cap, request, current);
    plan(cap, request, legacy);
    plan(cap, current, current);
    assert.throws(() => plan(cap, legacy));
    assert.throws(() => plan(cap, current, legacy));
    assert.throws(() => plan(cap, request, { ...current, image_mode: "file" }));
    assert.throws(() => plan(cap, {}, { ...current, image_mode: "file" }));
  });
}
