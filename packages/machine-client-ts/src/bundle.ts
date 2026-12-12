import { diagnostics } from "./bundle-diagnostics.js";
import { invalid, limit, validateGraph } from "./bundle-graph.js";
import { fields, MARKDOWN_ANALYSIS_LIMIT_BYTES, natural, PROOFREAD_REPORT_LIMIT_BYTES } from "./bundle-metadata.js";
import type {
  Artifact, Bundle, BundleLimits, Capture, Diagnostic, JsonObject, Plan, PlanInput, ServerIdentity,
  SessionOptions, Stage, StagedBundle,
} from "./types.js";

import { physicalMarkdown } from "./wire-slots.js";

export { diagnostics };

type Context = {
  server: ServerIdentity;
  taskId: string;
  stage: Stage;
  request: PlanInput;
  plan: Plan;
  limits: BundleLimits;
  signal: AbortSignal;
  sourceLength?: SessionOptions["sourceLength"];
};

const docx = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

// These contracts are keyed by exact advertised IDs. Optimizer IDs remain opaque.
const singleDocuments = new Map([
  ["convert.markdown.to_docx", docx], ["convert.markdown_source.to_docx", docx],
  ["convert.markdown_bound.to_docx", docx], ["validate.docx", docx],
  ["convert.markdown.to_xlsx", xlsx], ["merge.xlsx.tables", xlsx],
  ["transform.markdown.heading_numbering", "text/markdown"], ["merge.pdf.documents", "application/pdf"],
  ["analyze.markdown_source.resources", "application/vnd.docwen.markdown-resource-requests+json"],
]);
const orderedOutputs = new Map([
  ["convert.xlsx.to_csv", { role: "worksheet", media: "text/csv" }],
  ["convert.markdown_tables.to_csv", { role: "supplementary", media: "text/csv" }],
  ["render.pdf.to_png", { role: "image", media: "image/png" }],
  ["convert.tiff_frames.to_png", { role: "image", media: "image/png" }],
  ["split.pdf.every_page", { role: "section", media: "application/pdf" }],
  ["split.pdf.partition", { role: "section", media: "application/pdf" }],
]);
const wordToMarkdown = /^convert\.(docx|doc|wps|rtf|odt)\.to_markdown$/u;

function physicalPages(bundle: Bundle, plan: Plan, messages: readonly Diagnostic[]): void {
  const missing = new Set<string>();
  let pages = 0;
  for (const relation of bundle.relations) {
    if (relation.type === "fragment_of" && relation.role === "ocr_page") {
      pages++;
    } else if (relation.type === "resource_of" && relation.role === "image" &&
      plan.effective_options.preserve_resources !== false) {
      if (!relation.page_resource) missing.add(relation.source_artifact_id);
    } else throw invalid("Unexpected physical page relation.");
  }
  if ((pages > 0) !== (plan.effective_options.recognize_text === true)) {
    throw invalid("Physical page count contradicts recognition settings.");
  }
  for (const item of messages) {
    if (item.code === "resource_page_unresolved" && (!item.artifact_id || !missing.delete(item.artifact_id))) {
      throw invalid("Unexpected unresolved page diagnostic.");
    }
  }
  if (missing.size) throw invalid("Missing unresolved page diagnostic.");
}

function markdownSidecars(bundle: Bundle, plan: Plan, primary: string): void {
  for (const item of bundle.artifacts) {
    if (item.kind === "resource" ? !item.media_type.startsWith("image/") : item.media_type !== "text/markdown") {
      throw invalid("Unexpected OCR artifact media.");
    }
  }
  const options = plan.effective_options;
  if (wordToMarkdown.test(plan.capability_id)) {
    for (const relation of bundle.relations) {
      const image = relation.type === "resource_of" && relation.role === "image" && options.preserve_resources !== false;
      const text = relation.type === "fragment_of" && relation.role === "ocr_text" &&
        options.recognize_text === true && options.ocr_placement === "image_md";
      if (relation.target_artifact_id !== primary || !(image || text)) throw invalid("Unexpected DOCX sidecar.");
    }
  }
  if (plan.capability_id === "convert.png.to_ocr_markdown") {
    const image = bundle.relations.find(item => item.type === "resource_of" && item.role === "original");
    const text = bundle.relations.find(item => item.type === "fragment_of" && item.role === "ocr_text");
    if (bundle.artifacts.length !== 3 || !image || !text || image.target_artifact_id !== primary ||
      text.target_artifact_id !== primary || bundle.relations.length > 3 ||
      bundle.relations.some(item => item !== image && item !== text && !(item.type === "derived_from" &&
        item.role === "source" && item.source_artifact_id === text.source_artifact_id &&
        item.target_artifact_id === image.source_artifact_id))) throw invalid("Invalid image OCR sidecars.");
  }
}

function markupAndSheetSidecars(
  bundle: Bundle, plan: Plan, primary: string, byId: ReadonlyMap<string, Artifact>,
): void {
  const options = plan.effective_options;
  const sheet = plan.capability_id === "convert.xlsx.to_markdown";
  const keep = (sheet ? options.to_md_keep_images : options.preserve_resources) === true;
  const recognize = (sheet ? options.to_md_enable_ocr : options.recognize_text) === true;
  const mode = options.image_mode;
  // Base64 forces inline OCR. Omitted or discarded images can still yield OCR fragments.
  const fragments = recognize && options.ocr_placement === "image_md" && mode !== "base64";
  for (const relation of bundle.relations) {
    const media = byId.get(relation.source_artifact_id)!.media_type;
    if (relation.target_artifact_id === primary) {
      if (relation.type === "fragment_of" && relation.role === "ocr_text" &&
        fragments && media === "text/markdown") continue;
      if (relation.type === "resource_of" && keep) {
        if (/^image\//iu.test(media)) {
          if (relation.role === "image" && (mode === "file" || mode === "embed")) continue;
        } else if (relation.role === "original" &&
          (plan.capability_id === "convert.enex.to_markdown" || plan.capability_id === "convert.html.to_markdown")) continue;
      }
    }
    throw invalid("Unexpected Markdown sidecar.");
  }
}

function gongwenSidecars(
  bundle: Bundle, plan: Plan, primary: string, byId: ReadonlyMap<string, Artifact>,
): void {
  const { preserve_resources, image_mode } = plan.effective_options;
  const keepImages = preserve_resources === true && (image_mode === "file" || image_mode === "embed");
  // Recognition stays inline. Every document other than the primary must be
  // a direct attachment, and either document kind can own extracted images.
  for (const relation of bundle.relations) {
    const media = byId.get(relation.source_artifact_id)!.media_type;
    if (relation.type === "attachment_of" && relation.role === "attachment" &&
      relation.target_artifact_id === primary && media === "text/markdown") continue;
    if (relation.type === "resource_of" && relation.role === "image" && keepImages &&
      byId.get(relation.target_artifact_id)!.kind === "document" &&
      (media.startsWith("image/") || media === "application/octet-stream")) continue;
    throw invalid("Unexpected Gongwen attachment or image.");
  }
}

function output(bundle: Bundle, { request, plan }: Pick<Context, "request" | "plan">, messages: readonly Diagnostic[]): void {
  const shape = plan.output_shape;
  const id = plan.capability_id;
  const isPhysical = physicalMarkdown.test(id);
  if (id !== request.capability.capability_id || shape.atomic_bundle !== true ||
    (!isPhysical && shape.relation_payloads?.length) ||
    (shape.cardinality === "one" && bundle.artifacts.length !== 1) ||
    bundle.artifacts.some(item => !shape.artifact_kinds.includes(item.kind)) ||
    bundle.relations.some(item => !shape.relation_types.includes(item.type) ||
      (item.page_fragment && !shape.relation_payloads?.includes("page_fragment")) ||
      (item.page_resource && !shape.relation_payloads?.includes("page_resource")))) {
    throw invalid("Bundle does not match the accepted plan.");
  }
  const byId = new Map(bundle.artifacts.map(item => [item.artifact_id, item]));
  const selected = bundle.entries.find(entry => entry.preferred);
  const primaryMarkdown = (): string => {
    if (shape.cardinality !== "many" || !selected || selected.role !== "primary" || selected.ordinal !== 0 ||
      bundle.entries.length !== 1 || byId.get(selected.artifact_id)!.kind !== "document" ||
      byId.get(selected.artifact_id)!.media_type !== "text/markdown") {
      throw invalid("Expected a single preferred primary Markdown document.");
    }
    return selected.artifact_id;
  };
  const optimizer = request.capability.optimization_id;
  const ordered = optimizer === undefined ? orderedOutputs.get(id) : undefined;
  for (const entry of bundle.entries) {
    if ((ordered || !selected || entry.preferred) &&
      !request.capability.output_media_types.includes(byId.get(entry.artifact_id)!.media_type)) {
      throw invalid("Bundle entry has unexpected output media.");
    }
  }
  if (optimizer !== undefined) {
    const primary = primaryMarkdown();
    if (request.capability.operation === "transform" && optimizer === "gongwen") {
      gongwenSidecars(bundle, plan, primary, byId);
    }
    return;
  }
  if (ordered) {
    // Generic Bundle peers may omit preference. These Core operations publish
    // one preferred output and a contiguous zero-based series.
    const kind = ordered.role === "section" ? "document" : "resource";
    if (!selected || shape.cardinality !== "many" || bundle.entries.length !== bundle.artifacts.length ||
      (id === "split.pdf.partition" && (bundle.entries.length !== 2 || selected.ordinal !== 0)) ||
      bundle.relations.length || bundle.artifacts.some(item => item.kind !== kind || item.media_type !== ordered.media) ||
      bundle.entries.some(entry => entry.role !== ordered.role || entry.ordinal >= bundle.entries.length)) {
      throw invalid("Invalid ordered output series.");
    }
    return;
  }
  const single = singleDocuments.get(id);
  const report = id === "validate.markdown";
  const image = id === "merge.images.to_tiff";
  if (single || report || image) {
    const role = report ? "supplementary" : image ? "image" : "primary";
    const kind = single ? "document" : "resource";
    const media = single ?? (image ? "image/tiff" : "application/json");
    if (shape.cardinality !== "one" || bundle.artifacts.length !== 1 || !selected ||
      selected.role !== role || selected.ordinal !== 0 || bundle.artifacts[0]!.kind !== kind ||
      bundle.artifacts[0]!.media_type !== media) throw invalid("Unexpected single-output entry.");
    const bytes = bundle.artifacts[0]!.size_bytes;
    if ((report && bytes > PROOFREAD_REPORT_LIMIT_BYTES) ||
      (id === "analyze.markdown_source.resources" && bytes > MARKDOWN_ANALYSIS_LIMIT_BYTES)) limit();
    return;
  }

  const isWord = wordToMarkdown.test(id);
  const isImage = id === "convert.png.to_ocr_markdown";
  const isMarkupOrSheet = /^convert\.(html|enex|xlsx)\.to_markdown$/u.test(id);
  if (isMarkupOrSheet) markupAndSheetSidecars(bundle, plan, primaryMarkdown(), byId);
  if (isPhysical || isWord || isImage) {
    markdownSidecars(bundle, plan, primaryMarkdown());
    if (isPhysical) physicalPages(bundle, plan, messages);
  }
}

function metrics(value: unknown): StagedBundle["metrics"] {
  const { duration_ms, input_bytes, output_bytes } =
    fields(value, ["duration_ms", "input_bytes", "output_bytes"], [], "metrics", invalid);
  // Service counters may include intermediates. Only captured files prove delivered bytes.
  if (!natural(duration_ms) || !natural(input_bytes) || !natural(output_bytes)) throw invalid("Invalid task metrics.");
  return Object.freeze({ duration_ms, input_bytes, output_bytes });
}

function deeplyFrozen(value: unknown): boolean {
  return value === null || typeof value !== "object" ||
    (Object.isFrozen(value) && Object.values(value).every(deeplyFrozen));
}

/** Reuse the decoder's frozen graph. Copy mutable metadata without freezing caller objects. */
function snapshot<T>(value: T): T {
  if (value === null || typeof value !== "object" || deeplyFrozen(value)) return value;
  const copy = Array.isArray(value) ? value.map(snapshot) :
    Object.fromEntries(Object.entries(value).map(([key, child]) => [key, snapshot(child)]));
  return Object.freeze(copy) as T;
}

/** Freezing a Map leaves its internal entries writable. Only expose read operations. */
function readonlyCaptures(captures: Map<string, Capture>): ReadonlyMap<string, Capture> {
  const view: ReadonlyMap<string, Capture> = {
    size: captures.size,
    get: key => captures.get(key),
    has: key => captures.has(key),
    entries: () => captures.entries(),
    keys: () => captures.keys(),
    values: () => captures.values(),
    [Symbol.iterator]: () => captures.entries(),
    forEach(callback, thisArg) {
      for (const [key, value] of captures) callback.call(thisArg, value, key, view);
    },
  };
  return Object.freeze(view);
}

/** Validate even a late terminal without touching the stage or consulting cancellation state. */
export function validateCompleted(
  completed: JsonObject,
  context: Omit<Context, "stage" | "signal">,
): Omit<StagedBundle, "captures"> {
  const { limits, taskId, server, request, sourceLength } = context;
  const bundle = validateGraph(completed.bundle, limits);
  if (completed.task_id !== taskId || bundle.task_id !== taskId || bundle.producer.product_version !== server.version) {
    throw invalid("Task or producer mismatch.");
  }
  const counters = metrics(completed.metrics);
  const ids = new Set(bundle.artifacts.map(item => item.artifact_id));
  const messages = diagnostics(completed.diagnostics, request.inputs, ids, sourceLength ?? (() => NaN));
  output(bundle, context, messages);
  return Object.freeze({ bundle: snapshot(bundle), diagnostics: snapshot(messages), metrics: counters });
}

/** Only the host can resolve locators, retain private copies and authorize final publication. */
export async function capture(completed: JsonObject, context: Context): Promise<StagedBundle> {
  const { signal, stage } = context;
  signal.throwIfAborted();
  return captureValidated(validateCompleted(completed, context), stage, signal);
}

export async function captureValidated(
  validated: Omit<StagedBundle, "captures">,
  stage: Stage,
  signal: AbortSignal,
  check: () => void = () => signal.throwIfAborted(),
): Promise<StagedBundle> {
  signal.throwIfAborted();
  const captures = new Map<string, Capture>();
  const identities = new Set<string>();
  const handles = new Set<object>();
  const root = stage.root;
  for (const item of validated.bundle.artifacts) {
    check();
    const captured = await stage.capture(item.locator, item.size_bytes, signal);
    check();
    if (!captured) throw invalid("Missing captured artifact.");
    const { identity, bytes, sha256, handle } = captured;
    if (stage.root !== root || typeof identity !== "string" || !identity ||
      identities.has(identity) || !handle || typeof handle !== "object" || handles.has(handle) ||
      bytes !== item.size_bytes || sha256 !== item.sha256) {
      throw invalid("Captured artifact identity, size or digest mismatch.");
    }
    identities.add(identity);
    handles.add(handle);
    captures.set(item.artifact_id, Object.freeze({ identity, bytes, sha256, handle }));
  }
  return Object.freeze({ ...validated, captures: readonlyCaptures(captures) });
}
