import { isMarkdownNavigation } from "./markdown-navigation.js";
import { validateSlots } from "./wire-slots.js";
import { MachineError } from "./session-errors.js";
import type { Capability, JsonObject, JsonValue } from "./types.js";
import { array, check, distinct, enumeration, object, text, uint, validateLogicalPath } from "./wire-values.js";

// A peer may narrow a known route's options, never grant new permissions.
// Only values actually used by a plan (including defaults) need local support.
type Rule = (value: JsonValue) => void;
type Fields = Readonly<Record<string, Rule>>;
const bool: Rule = value => check(typeof value === "boolean");
const string: Rule = value => text(value, 0);
const choices = (values: string): Rule => value => enumeration(value, values);
const integer = (min: number, max: number): Rule => value => check(uint(value, min) <= max);
const template = (target: string): Rule => value => {
  const id = text(value);
  check(id.startsWith("template." + target + ".") && /^template\.(?:docx|xlsx)\.[0-9a-f]{64}$/u.test(id));
};
function validate(fields: Fields, values: JsonObject): void {
  for (const [name, value] of Object.entries(values)) {
    check(Object.hasOwn(fields, name));
    fields[name]!(value);
  }
}

const proofread = {
  enable_symbol_pairing: bool, enable_symbol_correction: bool, enable_typos_rule: bool, enable_sensitive_word: bool,
};
const dialect = {
  structural_tables: bool, captions_references: bool, extended_headings: bool, typed_endnotes: bool,
};
const markdown_extensions: Rule = value => {
  const directions = object(value, "", "input output");
  for (const flags of Object.values(directions)) validate(dialect, object(flags));
};

const legacyBindings: Rule = value => {
  const bindings = object(value, "authored_sha256 images", "wiki_links");
  check(/^[0-9a-f]{64}$/u.test(text(bindings.authored_sha256)));
  for (const image of array(bindings.images)) {
    const item = object(image, "authored_token logical_path");
    text(item.authored_token);
    validateLogicalPath(item.logical_path);
  }
  if (bindings.wiki_links !== undefined) for (const link of array(bindings.wiki_links)) {
    const item = object(link, "authored_token href");
    text(item.authored_token);
    const href = text(item.href);
    check(/^(?:mailto|obsidian):/iu.test(href) || isMarkdownNavigation(href));
  }
};

const numbering = { remove_numbering: bool, add_numbering: bool, numbering_scheme: string };
const documentOptions = {
  markdown_extensions, template_name: template("docx"),
  locale: choices("zh_CN en_US de_DE es_ES fr_FR ja_JP ko_KR pt_BR ru_RU vi_VN zh_TW ar_SA"),
  heading_merge_mode: choices("punct_required never always"),
};
const authored = { ...documentOptions, ...numbering, heading_numbering_render_mode: choices("text word_native") };
const postprocess: Rule = value => validate(proofread, object(value));
const segmented = { ...authored, source_segments: (value: JsonValue) => array(value, 1) };
const ocr = {
  recognize_tables: bool, ocr_language: choices("auto chinese chinese_cht english japanese korean latin cyrillic"),
};
const physical = { ...ocr, recognize_text: bool, preserve_resources: bool };
const layout = { ...physical, image_mode: choices("file"), render_dpi: integer(72, 600) };
const images = {
  image_mode: choices("file base64 embed omit"),
  image_link_style: choices("wiki_embed wiki_link markdown_embed markdown_link"),
};
const markup = { ...images, ...physical, ocr_placement: choices("image_md main_md") };
const tables = { table_merge_strategy: choices("fill empty marker") };
const documents = { ...markup, ...tables, ...numbering, markdown_extensions, export_numbering_markers: bool };
const gongwen = { ...physical, ...images, ...tables, ...numbering, locale: string };

const rules = new Map<string, Fields>([
  ["convert.markdown.to_docx", { ...documentOptions, template_name: value => {
    // Older resolved-numbering plans report "" as their server-selected template.
    if (value !== "") documentOptions.template_name(value);
  }}],
  ["convert.markdown.to_xlsx", { markdown_extensions, template_name: template("xlsx") }],
  ["convert.markdown_source.to_docx", { ...authored, proofread: postprocess, markdown_resource_bindings: legacyBindings }],
  ["analyze.markdown_source.resources", segmented],
  ["convert.markdown_bound.to_docx", { ...segmented, proofread: postprocess, resource_bindings: value => object(value) }],
  ["convert.html.to_markdown", markup],
  ["convert.enex.to_markdown", markup],
  ["convert.tiff.to_markdown", physical],
  ["convert.xlsx.to_markdown", {
    ...images, ...ocr, ...tables, markdown_extensions, ocr_placement: markup.ocr_placement,
    to_md_keep_images: bool, to_md_enable_ocr: bool,
  }],
  ["validate.docx", proofread],
  ["validate.markdown", { ...proofread, skip_code_blocks: bool, skip_quote_blocks: bool }],
  ["transform.markdown.heading_numbering", numbering],
  ["merge.xlsx.tables", { merge_mode: choices("row col cell"), offset_range: integer(0, 50) }],
  ["merge.images.to_tiff", { mode: choices("smart rgb RGB"), keep_alpha: bool }],
  ["split.pdf.partition", { pages: value => distinct(array(value, 1).map(page => uint(page, 1))) }],
]);
for (const format of ["pdf", "ofd", "xps"]) rules.set("convert." + format + ".to_markdown", layout);
for (const format of ["docx", "doc", "wps", "rtf", "odt"]) {
  rules.set("convert." + format + ".to_markdown", documents);
}

function fieldsFor(capability: Capability): Fields | undefined {
  if (capability.optimization_id === undefined) return rules.get(capability.capability_id);
  validateSlots(capability);
  return gongwen;
}

// Required fields and defaults affect every plan. Unknown optional fields
// can be ignored until the caller actually supplies them.
export function validateOptionDeclarations(capability: Capability, required: readonly string[], defaults: JsonObject): void {
  const id = capability.capability_id;
  const fields = fieldsFor(capability);
  for (const key of required) check(fields && Object.hasOwn(fields, key));
  // Through Core 0.23.1 document import declared these three defaults together.
  // Later catalogs inherit the user's numbering policy instead.
  const legacyNumbering = fields === documents &&
    ["remove_numbering", "add_numbering", "numbering_scheme"].every(key => Object.hasOwn(defaults, key));
  const scheme = legacyNumbering || id === "transform.markdown.heading_numbering" || fields === gongwen;
  const values: JsonObject = {
    heading_merge_mode: "punct_required", ocr_language: "auto", image_mode: "file",
    image_link_style: fields === gongwen ? "markdown_embed" : "wiki_embed",
    ocr_placement: fields === documents ? "main_md" : "image_md", table_merge_strategy: "fill",
    render_dpi: 200, recognize_text: false, preserve_resources: true,
    to_md_keep_images: true, to_md_enable_ocr: false,
    mode: "smart", keep_alpha: true, merge_mode: "cell", offset_range: 10,
    ...(scheme ? { remove_numbering: true, add_numbering: false, numbering_scheme: "gongwen_standard" } : {}),
    ...(id === "validate.markdown" ? {
      enable_symbol_pairing: true, enable_symbol_correction: true, enable_typos_rule: true,
      enable_sensitive_word: true, skip_code_blocks: true, skip_quote_blocks: false,
    } : {}),
    ...(id === "convert.markdown.to_docx" ? { template_name: "" } : {}),
  };
  for (const [key, value] of Object.entries(defaults)) {
    check(fields && Object.hasOwn(fields, key) && Object.hasOwn(values, key) && values[key] === value);
  }
}

export function validateContractOptions(capability: Capability, values: JsonObject): void {
  const fields = fieldsFor(capability);
  validate(fields ?? {}, values);
  if (fields === documents) check(values.image_mode !== "base64" || values.ocr_placement !== "image_md");
  if (capability.capability_id === "split.pdf.partition") check(Object.hasOwn(values, "pages"));
}

export function validateProofreading(request: JsonObject, effective?: JsonObject): void {
  validate(proofread, request);
  if (effective) {
    validate(proofread, effective);
    check(Object.keys(effective).length === 4);
    for (const [key, value] of Object.entries(request)) check(effective[key] === value);
  }
  const settings = effective ?? request;
  if (Object.keys(settings).length === 4 && !Object.values(settings).includes(true)) {
    check(!effective);
    throw new MachineError("rpc", "task/plan", "proofread_no_rules_enabled", false, "invalid_request");
  }
}
