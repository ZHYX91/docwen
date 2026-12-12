import type { Capability, JsonObject, JsonValue } from "./types.js";
import { array, check, distinct, equal, object, strings, text, uint } from "./wire-values.js";

// Execute no remote patterns, references or code. Only support the option vocabulary
// published by Machine, independent of the host's JSON Schema implementation.
const patterns = new Map([
  [String.raw`^template\.docx\.[0-9a-f]{64}$`, /^template\.docx\.[0-9a-f]{64}$/u],
  [String.raw`^template\.xlsx\.[0-9a-f]{64}$`, /^template\.xlsx\.[0-9a-f]{64}$/u],
  ["^[0-9a-f]{64}$", /^[0-9a-f]{64}$/u],
]);

const common = "type default description enum const $schema title";
const fields = new Map([
  ["object", "properties required additionalProperties"],
  ["array", "items minItems maxItems uniqueItems"],
  ["integer", "minimum maximum"],
  ["number", "minimum maximum"],
  ["boolean", ""],
  ["string", "pattern minLength maxLength"],
]);

function schema(value: unknown): JsonObject {
  const rule = object(value);
  const specific = fields.get(text(rule.type));
  check(specific !== undefined);
  const allowed = new Set((common + " " + specific).split(" "));
  for (const key of Object.keys(rule)) check(allowed.has(key) || key.startsWith("x-docwen-"));
  if (rule.type === "object") {
    const properties = object(rule.properties === undefined ? {} : rule.properties);
    if (rule.required !== undefined) {
      for (const key of strings(rule.required)) check(Object.hasOwn(properties, key));
    }
    if (rule.additionalProperties !== false) schema(rule.additionalProperties);
    for (const property of Object.values(properties)) schema(property);
  }
  if (rule.type === "array") schema(rule.items);
  if (rule.uniqueItems !== undefined) check(typeof rule.uniqueItems === "boolean");
  if (rule.pattern !== undefined) check(patterns.has(text(rule.pattern)));
  for (const [low, high] of [["minLength","maxLength"], ["minItems","maxItems"], ["minimum","maximum"]] as const) {
    const min = rule[low], max = rule[high];
    for (const bound of [min, max]) if (bound !== undefined) {
      if (low === "minimum") check(typeof bound === "number" && Number.isFinite(bound));
      else uint(bound);
    }
    if (min !== undefined && max !== undefined) check(Number(min) <= Number(max));
  }
  if (rule.const !== undefined) matches(rule.const, rule);
  if (rule.enum !== undefined) {
    const values = distinct(array(rule.enum, 1));
    for (const option of values) {
      check(typeof option !== "object");
      matches(option, rule, false);
    }
  }
  if (rule.default !== undefined) matches(rule.default, rule);
  return rule;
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
      if (rule.pattern !== undefined) check(patterns.get(text(rule.pattern))?.test(text(value, 0)));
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

export function validateSchema(value: unknown): void {
  // Some v2 traces use {} to advertise no named options. Do not infer caller permissions.
  if (!Object.keys(object(value)).length) return;
  const rule = schema(value);
  check(rule.type === "object" && rule.additionalProperties === false);
  object(rule.properties);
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

export function validateOptions(capability: Capability, request: JsonObject, effective?: JsonObject): void {
  const id = capability.capability_id;
  const rule = Object.keys(capability.options_schema).length ? capability.options_schema :
    { type: "object", properties: {}, additionalProperties: false };
  const properties = object(rule.properties);
  const additions = fixed.get(id) ?? {};
  if (effective) {
    const supplied = Object.fromEntries(Object.entries(effective).filter(([key]) => !Object.hasOwn(additions, key)));
    for (const [key, value] of Object.entries(additions)) check(equal(effective[key], value));
    matches(supplied, rule);
    for (const [key, property] of Object.entries(properties)) {
      const fallback = object(property).default;
      if (fallback !== undefined && !Object.hasOwn(request, key)) check(equal(effective[key], fallback));
    }
    for (const [key, value] of Object.entries(request)) {
      if ((id === analyze || id === bound) && key === "markdown_extensions") continue;
      check(equal(effective[key], value));
    }
  } else {
    matches(request, rule);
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
