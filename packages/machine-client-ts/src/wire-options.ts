import { validateContractOptions, validateOptionDeclarations, validateProofreading } from "./wire-contracts.js";
import type { Capability, JsonObject, JsonValue } from "./types.js";
import { array, check, distinct, equal, object, strings, text, uint } from "./wire-values.js";

// Execute no remote patterns, references or code. Only support the option vocabulary
// published by Machine, independent of the host's JSON Schema implementation.
const patterns = new Map([
  [String.raw`^template\.docx\.[0-9a-f]{64}$`, /^template\.docx\.[0-9a-f]{64}$/u],
  [String.raw`^template\.xlsx\.[0-9a-f]{64}$`, /^template\.xlsx\.[0-9a-f]{64}$/u],
  ["^[0-9a-f]{64}$", /^[0-9a-f]{64}$/u],
]);

const common = "type default description enum const $schema title x-docwen-resource-kind x-docwen-resource-target x-docwen-status";
const fields = new Map([
  ["object", "properties required additionalProperties"],
  ["array", "items minItems maxItems uniqueItems"],
  ["integer", "minimum maximum"],
  ["number", "minimum maximum"],
  ["boolean", ""],
  ["string", "pattern minLength maxLength"],
]);

// Discovery verifies schema structure without interpreting a newer vocabulary.
// Type-less constraints, union types and boolean subschemas can be well-formed
// even though this client cannot execute an operation using them.
function discover(value: unknown): void {
  if (typeof value === "boolean") return;
  const rule = object(value);
  if (rule.type !== undefined) {
    const types = Array.isArray(rule.type) ? strings(rule.type, 1) : [text(rule.type)];
    for (const type of types) check(type === "null" || fields.has(type));
  }
  if (rule.properties !== undefined) {
    for (const child of Object.values(object(rule.properties))) discover(child);
  }
  if (rule.items !== undefined) discover(rule.items);
  if (rule.additionalProperties !== undefined) discover(rule.additionalProperties);
  if (rule.required !== undefined) strings(rule.required);
  for (const key of ["allOf", "oneOf", "anyOf"]) {
    if (rule[key] !== undefined) for (const child of array(rule[key], 1)) discover(child);
  }
  if (rule.enum !== undefined) array(rule.enum, 1);
  if (rule.format !== undefined) text(rule.format);
  if (rule.$schema !== undefined) text(rule.$schema);
  if (rule.uniqueItems !== undefined) check(typeof rule.uniqueItems === "boolean");
  if (rule.pattern !== undefined) text(rule.pattern, 0);
  for (const [low, high] of [["minLength","maxLength"], ["minItems","maxItems"], ["minimum","maximum"]] as const) {
    const min = rule[low], max = rule[high];
    for (const bound of [min, max]) if (bound !== undefined) {
      if (low === "minimum") check(typeof bound === "number" && Number.isFinite(bound));
      else uint(bound);
    }
    if (min !== undefined && max !== undefined) check(Number(min) <= Number(max));
  }
}

// Selection must understand every constraint before sending a plan.
function requireSupported(value: unknown): void {
  const rule = object(value);
  const specific = fields.get(text(rule.type));
  check(specific !== undefined);
  const allowed = new Set((common + " " + specific).split(" "));
  for (const key of Object.keys(rule)) check(allowed.has(key));
  if (rule.$schema !== undefined) check(rule.$schema === "https://json-schema.org/draft/2020-12/schema");
  if (rule.pattern !== undefined) check(patterns.has(text(rule.pattern, 0)));
  if (rule.type === "object") {
    const properties = object(rule.properties ?? {});
    for (const key of strings(rule.required ?? [])) check(Object.hasOwn(properties, key));
    if (rule.additionalProperties !== false) requireSupported(rule.additionalProperties);
    for (const property of Object.values(properties)) requireSupported(property);
  }
  if (rule.type === "array") requireSupported(rule.items);
  if (rule.const !== undefined) matches(rule.const, rule);
  if (rule.enum !== undefined) {
    const values = distinct(array(rule.enum, 1));
    for (const option of values) {
      check(typeof option !== "object");
      matches(option, rule, false);
    }
  }
  if (rule.default !== undefined) matches(rule.default, rule);
}

function matches(value: JsonValue, rule: JsonObject, testEnum = true): void {
  if (rule.const !== undefined) check(rule.const === value);
  if (testEnum && rule.enum !== undefined) check(array(rule.enum).includes(value));
  switch (rule.type) {
    case "object": {
      const options = object(value);
      const properties = object(rule.properties === undefined ? {} : rule.properties);
      for (const key of strings(rule.required ?? [])) check(Object.hasOwn(options, key));
      for (const [key, item] of Object.entries(options)) {
        const child = Object.hasOwn(properties, key) ? properties[key] : rule.additionalProperties;
        matches(item, object(child));
      }
      return;
    }
    case "array": {
      const items = array(value, Number(rule.minItems ?? 0));
      check(items.length <= Number(rule.maxItems ?? Infinity));
      const child = object(rule.items);
      for (const item of items) matches(item, child);
      if (rule.uniqueItems) {
        check(child.type !== "object" && child.type !== "array");
        distinct(items);
      }
      return;
    }
    case "string":
      text(value, Number(rule.minLength ?? 0), Number(rule.maxLength ?? Infinity));
      if (rule.pattern !== undefined) {
        const pattern = patterns.get(text(rule.pattern, 0));
        if (pattern) check(pattern.test(text(value, 0)));
      }
      return;
    case "integer":
    case "number":
      check(typeof value === "number" && Number.isFinite(value) &&
        (rule.type !== "integer" || Number.isSafeInteger(value)) &&
        value >= Number(rule.minimum ?? -Infinity) && value <= Number(rule.maximum ?? Infinity));
      return;
    case "boolean":
      check(typeof value === "boolean");
      return;
    default:
      check(false);
  }
}

export const analyze = "analyze.markdown_source.resources";
export const bound = "convert.markdown_bound.to_docx";

export function validateSchema(value: unknown, selected = false): void {
  // Some v2 traces use {} to advertise no named options. Do not infer caller permissions.
  if (!Object.keys(object(value)).length) return;
  const rule = object(value);
  check(rule.type === "object" && rule.additionalProperties === false);
  const properties = object(rule.properties);
  discover(rule);
  for (const key of strings(rule.required ?? [])) check(Object.hasOwn(properties, key));
  if (selected) requireSupported(rule);
}

// Core supplies these even though callers may not request them.
const fixed = new Map<string, JsonObject>([
  ["render.pdf.to_png", {render_dpi: 150}],
  ["split.pdf.every_page", {split_mode: "every_page"}],
  ["split.pdf.partition", {split_mode: "custom"}],
  ["convert.png.to_ocr_markdown", {
    image_mode: "file", to_md_keep_images: true, to_md_enable_ocr: true, ocr_placement: "image_md",
  }],
]);

export function supportedOptions(capability: Capability) {
  validateSchema(capability.options_schema, true);
  const rule = Object.keys(capability.options_schema).length ? capability.options_schema :
    { type: "object", properties: {}, additionalProperties: false };
  const properties = object(rule.properties);
  const defaults = Object.fromEntries(Object.entries(properties).flatMap(([key, property]) => {
    const value = object(property).default;
    return value === undefined ? [] : [[key, value] as const];
  }));
  validateOptionDeclarations(capability, strings(capability.options_schema.required ?? []), defaults);
  return { rule, defaults };
}

export function validateOptions(capability: Capability, request: JsonObject, effective?: JsonObject): void {
  const id = capability.capability_id;
  const additions = fixed.get(id) ?? {};
  const { rule, defaults } = supportedOptions(capability);
  const expected = { ...defaults, ...request };
  matches(expected, rule);
  validateContractOptions(capability, expected);
  // Before 1.0 these routes reported the schema default even when inline
  // images forced OCR into the main document. Only an omitted setting can vary.
  if (expected.image_mode === "base64" &&
      ["convert.html.to_markdown", "convert.enex.to_markdown", "convert.xlsx.to_markdown"].includes(id)) {
    check(request.ocr_placement !== "image_md");
    if (defaults.ocr_placement === "image_md" && !Object.hasOwn(request, "ocr_placement") &&
        effective?.ocr_placement === "main_md") expected.ocr_placement = "main_md";
  }
  if (id === "validate.docx") {
    validateProofreading(request, effective);
    if (effective) matches(effective, rule);
    return;
  }
  if (effective) {
    // Only the 2.1 input dialect expands a sparse request. Optional settings
    // without defaults (including locale and proofread) must remain absent.
    if (id === analyze || id === bound) {
      expected.markdown_extensions = object(effective.markdown_extensions);
      matches(expected, rule);
    }
    check(equal(effective, { ...expected, ...additions }));
  }
  if (id !== bound) check(!Object.hasOwn(request, "resource_bindings"));
  if (id !== analyze && id !== bound) {
    check(!Object.hasOwn(request, "source_segments"));
    return;
  }
  check(!Object.hasOwn(request, "markdown_resource_bindings"));
  check(/^template\.docx\.[0-9a-f]{64}$/u.test(text(request.template_name)));
  const flags = "structural_tables captions_references extended_headings typed_endnotes";
  const sparse = object(object(request.markdown_extensions, "input").input, "", flags);
  for (const value of Object.values(sparse)) check(typeof value === "boolean");
  if (effective) {
    const full = object(object(effective.markdown_extensions, "input").input, flags);
    for (const [key, value] of Object.entries(full)) {
      check(typeof value === "boolean" && (!Object.hasOwn(sparse, key) || sparse[key] === value));
    }
  }
}
