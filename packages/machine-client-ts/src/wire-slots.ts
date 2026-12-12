import type { Capability, InputHandle } from "./types.js";
import { check } from "./wire-values.js";

type Slot = Capability["input_shape"]["slots"][number];
type Route = {
  operation: Capability["operation"];
  slots: readonly Slot[];
};

const markdown = "text/markdown";
const docx = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const pdf = "application/pdf";
const images = ["image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"];

function one(media: string, kind: InputHandle["kind"], role: InputHandle["role"] = "source"): Slot {
  return { role, kind, media_types: [media], min_items: 1, max_items: 1 };
}
function single(media: string, kind: InputHandle["kind"] = "resource",
  operation: Route["operation"] = "convert"): Route {
  return { operation, slots: [one(media, kind)] };
}
function merge(...media_types: string[]): Route {
  return { operation: "merge", slots: [{ role: "source", kind: "resource", media_types, min_items: 2 }] };
}

const source = one(markdown, "document");
const linked: Slot = { role: "linked_resource", kind: "resource", media_types: images, min_items: 0 };
const routes = new Map<string, Route>([
  ["convert.markdown.to_docx", { operation: "convert", slots: [
    one("application/vnd.docwen.resolved-document+json", "document", "neutral_document"),
    one("application/vnd.docwen.numbering-export-plan+json", "resource", "numbering_export_plan"),
  ] }],
  ["convert.markdown_source.to_docx", { operation: "convert", slots: [source, linked] }],
  ["analyze.markdown_source.resources", { operation: "inspect", slots: [source] }],
  ["convert.markdown_bound.to_docx", { operation: "convert", slots: [source, { ...linked, max_items: 255 }] }],
  ["convert.markdown.to_xlsx", single(markdown, "document")],
  ["convert.markdown_tables.to_csv", single(markdown, "document")],
  ["convert.html.to_markdown", single("text/html")],
  ["convert.enex.to_markdown", single("application/x-evernote")],
  ["convert.pdf.to_markdown", single(pdf)],
  ["convert.ofd.to_markdown", single("application/vnd.ofd")],
  ["convert.xps.to_markdown", single("application/vnd.ms-xpsdocument")],
  ["convert.xlsx.to_csv", single(xlsx)],
  ["convert.xlsx.to_markdown", single(xlsx)],
  ["convert.png.to_ocr_markdown", single("image/png")],
  ["convert.tiff_frames.to_png", single("image/tiff")],
  ["convert.tiff.to_markdown", single("image/tiff")],
  ["render.pdf.to_png", single(pdf, "resource", "render")],
  ["split.pdf.every_page", single(pdf, "resource", "transform")],
  ["split.pdf.partition", single(pdf, "resource", "transform")],
  ["validate.docx", single(docx, "document", "validate")],
  ["validate.markdown", single(markdown, "document", "validate")],
  ["transform.markdown.heading_numbering", single(markdown, "document", "transform")],
  ["merge.pdf.documents", merge(pdf)],
  ["merge.xlsx.tables", merge(xlsx)],
  ["merge.images.to_tiff", merge(...images, "image/tiff")],
]);

const documentMedia = {
  docx, doc: "application/msword", wps: "application/vnd.ms-works",
  odt: "application/vnd.oasis.opendocument.text", rtf: "application/rtf",
};
for (const [format, media] of Object.entries(documentMedia)) {
  routes.set("convert." + format + ".to_markdown", single(media, "document"));
}

function sameSet(actual: readonly string[], expected: readonly string[]): boolean {
  return actual.length === expected.length && expected.every(item => actual.includes(item));
}

// Optimization IDs identify the policy. A capability ID is only a wire handle.
// Do not let an optimizer borrow a reserved ordinary operation's authority.
function optimizer(cap: Capability): Route {
  check(cap.optimization_id === "gongwen" && cap.operation === "transform" && !routes.has(cap.capability_id));
  const type = cap.input_shape.slots[0]?.media_types[0];
  check(type && Object.values(documentMedia).includes(type));
  const shape = cap.output_shape;
  check(sameSet(cap.output_media_types, [markdown]) && shape.cardinality === "many" && shape.atomic_bundle === true &&
    sameSet(shape.artifact_kinds, ["document", "fragment", "resource"]) &&
    sameSet(shape.relation_types, ["fragment_of", "resource_of", "attachment_of"]) &&
    !shape.relation_payloads?.length);
  return single(type, "document", "transform");
}

export const physicalMarkdown = /^convert\.(pdf|ofd|xps|tiff)\.to_markdown$/u;

// Check a selected route independently of the peer's declared permissions.
// Discovery may include newer routes. They cannot authorize input handles.
export function validateSlots(cap: Capability): void {
  const route = cap.optimization_id === undefined ? routes.get(cap.capability_id) : optimizer(cap);
  check(route && route.operation === cap.operation && cap.input_shape.undeclared_roles === "reject");
  check(!cap.output_shape.relation_payloads?.length || physicalMarkdown.test(cap.capability_id));
  const slots = cap.input_shape.slots;
  check(slots.length === route.slots.length);
  for (const expected of route.slots) {
    const actual = slots.find(slot => slot.role === expected.role);
    check(actual && actual.kind === expected.kind && actual.min_items === expected.min_items &&
      actual.max_items === expected.max_items && actual.media_types.length === expected.media_types.length &&
      expected.media_types.every(type => actual.media_types.includes(type)));
  }
}
