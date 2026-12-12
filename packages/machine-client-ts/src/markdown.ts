import { MarkdownError } from "./data-errors.js";
import { isBytes } from "./bytes.js";
import { MARKDOWN_ANALYSIS_LIMIT_BYTES } from "./bundle-metadata.js";
import { encodeJsonObject, parseUnsignedIntegerObject } from "./json.js";
import { isMarkdownNavigation } from "./markdown-navigation.js";
import { sourceSegments, toUtf16Ranges } from "./text.js";
import type { SourceSegment, TextOptions, VerifiedText } from "./text.js";
import type { Artifact, Diagnostic, InputHandle, JsonObject, Span } from "./types.js";
import { input } from "./wire-catalog.js";
import { equal, object } from "./wire-values.js";

export const MARKDOWN_SOURCE_LIMIT_BYTES = 32 * 1024 * 1024;
export { MARKDOWN_ANALYSIS_LIMIT_BYTES };
export const MARKDOWN_BINDING_LIMIT_BYTES = 4 * 1024 * 1024;
const schema = "docwen.markdown_resource_requests.v1";
const grammar = "docwen.markdown_semantics.v3";
const bindingSchema = "docwen.markdown_resource_bindings.v1";
const flags = ["structural_tables", "extended_headings", "typed_endnotes", "captions_references"] as const;
const encoder = new TextEncoder();
const verified = new WeakSet<MarkdownAnalysis>();

// Python str.isspace() includes NEL and the four information separators, but not BOM.
const coreSpace = /[\p{White_Space}\u001c-\u001f]/u;
const coreSpaces = new RegExp(coreSpace.source + "+", "gu");

function skipSpace(text: string, start: number, end: number): number {
  while (start < end && coreSpace.test(text[start]!)) start++;
  return start;
}

export type MarkdownResourceRequest = {
  readonly id: string;
  readonly segment_id: string;
  readonly range: Span;
  readonly token_sha256: string;
  readonly target: string;
  readonly target_range: Span;
} & (
  | { readonly syntax: "wiki"; readonly kind: "image" | "wiki_embed" | "wiki_navigation"; readonly definition_range?: never;
      readonly reference_prefixes?: never; readonly definition_prefixes?: never }
  | { readonly syntax: "inline"; readonly kind: "image"; readonly definition_range?: never;
      readonly reference_prefixes?: never; readonly definition_prefixes?: never }
  | { readonly syntax: "full" | "collapsed" | "shortcut"; readonly kind: "image"; readonly definition_range: Span;
      readonly reference_prefixes: readonly number[]; readonly definition_prefixes: readonly number[] }
);

export type MarkdownAnalysis = {
  readonly schema: typeof schema;
  readonly grammar: typeof grammar;
  readonly source: NonNullable<Diagnostic["source"]>;
  readonly consumption: {
    readonly template_id: string;
    readonly template_sha256: string;
    readonly policy_sha256: string;
  };
  readonly markdown_extensions: { readonly input: Readonly<Record<typeof flags[number], boolean>> };
  readonly source_segments: readonly SourceSegment[];
  readonly requests: readonly MarkdownResourceRequest[];
  readonly analysis_sha256: string;
};

export type MarkdownAnalysisOptions = Pick<TextOptions, "sha256" | "signal"> & {
  /** Identity from the verified analysis bundle, never derived from the captured bytes. */
  readonly artifact: Pick<Artifact, "sha256" | "size_bytes">;
  readonly parts?: readonly VerifiedText[];
};

export type MarkdownBinding = { readonly id: string } & (
  | { readonly input_id: string; readonly href?: never; readonly status?: never }
  | { readonly href: string; readonly input_id?: never; readonly status?: never }
  | { readonly status: "literal"; readonly input_id?: never; readonly href?: never }
);
export type MarkdownBindings = {
  readonly schema: typeof bindingSchema;
  readonly source: MarkdownAnalysis["source"];
  readonly analysis_sha256: string;
  readonly items: readonly MarkdownBinding[];
};

export { MarkdownError } from "./data-errors.js";

function requireThat(condition: unknown, code: MarkdownError["code"] = "invalid_markdown_analysis"): asserts condition {
  if (!condition) throw new MarkdownError(code);
}

function digest(value: unknown): value is string {
  return typeof value === "string" && /^[0-9a-f]{64}$/u.test(value);
}

function inside(value: unknown, owner: Span): Span {
  const { start, end } = object(value, "start end");
  requireThat(typeof start === "number" && typeof end === "number" &&
    Number.isSafeInteger(start) && Number.isSafeInteger(end) &&
    start >= owner.start && start < end && end <= owner.end);
  return { start, end };
}

function requirePrefixes(value: unknown): asserts value is readonly number[] {
  requireThat(Array.isArray(value) && value.every(n =>
    Number.isSafeInteger(n) && n >= 0 && n <= MARKDOWN_SOURCE_LIMIT_BYTES));
}

function validateRequests(requests: readonly unknown[], parts: readonly SourceSegment[]) {
  const segments = new Map(parts.map(part => [part.id, part.range]));
  const spans: Span[] = [];
  const definitions = new Map<number, { end: number; target: string; range: Span; prefixes: readonly number[] }>();
  let cursor = 0;
  for (const [index, value] of requests.entries()) {
    const item = object(value, "id segment_id kind syntax range token_sha256 target_range target",
      "definition_range reference_prefixes definition_prefixes");
    requireThat(item.id === "r" + (index + 1) && digest(item.token_sha256) && typeof item.segment_id === "string");
    const segment = segments.get(item.segment_id);
    requireThat(segment);
    const mark = inside(item.range, segment);
    requireThat(mark.start >= cursor);
    cursor = mark.end;
    const { kind, syntax, target } = item;
    requireThat(kind === "image" || (syntax === "wiki" && (kind === "wiki_navigation" || kind === "wiki_embed")));
    requireThat(typeof target === "string" && target.length > 0 && target.length <= 8192 &&
      [...target].length <= 4096 && !/[\u0000-\u001f\u007f]/u.test(target));
    // Wiki titles are literal. Probe encoded ASCII only for unsafe prefixes
    // and control bytes, never rewrite the name or treat a bare % as a URI error.
    const decoded = syntax === "wiki"
      ? target.replace(/%([0-7][a-f0-9])/giu, (_, octet: string) => String.fromCharCode(parseInt(octet, 16)))
      : decodeURIComponent(target);
    const local = decoded.trim();
    requireThat(local && !/^(?:[\\/]|[a-z][a-z0-9+.-]*:)/iu.test(local) && !/[\u0000-\u001f\u007f]/u.test(decoded));
    if (syntax === "inline" || syntax === "wiki") {
      requireThat(!Object.hasOwn(item, "definition_range") && !Object.hasOwn(item, "reference_prefixes") &&
        !Object.hasOwn(item, "definition_prefixes"));
      spans.push(mark, inside(item.target_range, mark));
    } else {
      requireThat(syntax === "full" || syntax === "collapsed" || syntax === "shortcut");
      requirePrefixes(item.reference_prefixes);
      requirePrefixes(item.definition_prefixes);
      const definition = inside(item.definition_range, segment);
      requireThat(definition.end <= mark.start || definition.start >= mark.end);
      const range = inside(item.target_range, definition);
      const previous = definitions.get(definition.start);
      if (previous) {
        requireThat(previous.end === definition.end && previous.target === target && equal(previous.range, range) &&
          equal(previous.prefixes, item.definition_prefixes));
      } else {
        definitions.set(definition.start, { end: definition.end, target, range, prefixes: item.definition_prefixes });
      }
      spans.push(mark, range);
    }
  }
  // Multiple uses may share an identical definition, never its text with an active mark.
  const occupied = spans.filter((_, i) => i % 2 === 0);
  for (const [start, { end }] of definitions) occupied.push({ start, end });
  occupied.sort((a, b) => a.start - b.start);
  for (let i = 1; i < occupied.length; i++) requireThat(occupied[i - 1]!.end <= occupied[i]!.start);
  for (const [start, { end, range }] of definitions) spans.push({ start, end }, range);
  return { spans, definitions };
}

function readAnalysis(
  bytes: Uint8Array, source: VerifiedText, parts: readonly SourceSegment[], effective: JsonObject,
): { report: Omit<MarkdownAnalysis, "analysis_sha256">; ranges: readonly Span[]; labels: Map<number, string> } {
  const data = object(parseUnsignedIntegerObject(bytes),
    "schema grammar source consumption markdown_extensions source_segments requests");
  requireThat(data.schema === schema && data.grammar === grammar);
  requireThat(equal(data.source, {
    input_id: source.input_id, sha256: source.sha256, encoding: "utf-8",
    coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive",
  }) && equal(parts, data.source_segments) && equal(parts, effective.source_segments), "markdown_source_mismatch");
  const template = object(data.consumption, "template_id template_sha256 policy_sha256");
  const extensions = object(object(data.markdown_extensions, "input").input, flags.join(" "));
  requireThat(typeof template.template_id === "string" && /^template\.docx\.[a-f0-9]{64}$/u.test(template.template_id) &&
    digest(template.template_sha256) && digest(template.policy_sha256) && flags.every(k => typeof extensions[k] === "boolean"));
  requireThat(template.template_id === effective.template_name &&
    equal(data.markdown_extensions, effective.markdown_extensions), "markdown_policy_mismatch");
  requireThat(Array.isArray(data.requests));
  requireThat(data.requests.length <= 16384, "markdown_analysis_limit");
  const { spans, definitions } = validateRequests(data.requests, parts);
  const ranges = toUtf16Ranges(source, spans);
  const labels = new Map<number, string>();
  // Each definition is checked once, even for many uses of the same image.
  let i = data.requests.length * 2;
  for (const definition of definitions.values()) {
    const destination = ranges[i + 1]!;
    labels.set(destination.start, checkDestination(source.text, destination, ranges[i]!, definition.prefixes));
    i += 2;
  }
  return { report: data as Omit<MarkdownAnalysis, "analysis_sha256">, ranges, labels };
}

function escaped(text: string, offset: number): boolean {
  let i = offset;
  while (i && text[i - 1] === "\\") i--;
  return (offset - i) % 2 === 1;
}

// Inspect only the supplied token. Core requires balanced brackets inside code
// spans and treats an even run of backslashes before ] as another opening.
function labelEnd(token: string, start: number): number {
  // A run opens code only when a later run has exactly the same width.
  // Index the last run per width once so unmatched openers never rescan the label.
  let last: Map<number, number> | undefined;
  let depth = 1;
  let code = 0;
  let brackets = 0;
  for (let i = start + 1; i < token.length; i++) {
    if (token[i] === "`") {
      if (!last) {
        last = new Map();
        for (const run of token.matchAll(/`+/gu)) last.set(run[0].length, run.index);
      }
      const first = i;
      while (token[i + 1] === "`") i++;
      let width = i - first + 1;
      if (code) {
        if (width === code) {
          requireThat(brackets === 0);
          code = 0;
        }
      } else {
        // Core retries each suffix of an unmatched run as an opener.
        while (width && (last.get(width) ?? -1) <= i) width--;
        code = width;
      }
    } else if (code) {
      if (token[i] === "[") brackets++;
      if (token[i] === "]") requireThat(--brackets >= 0);
    } else if (token[i] === "\\") {
      i++;
    } else if (token[i] === "[" || (token[i] === "]" && token[i - 1] === "\\")) {
      depth++;
    } else if (token[i] === "]" && --depth === 0) return i;
  }
  throw new MarkdownError("invalid_markdown_analysis");
}

const containers = /^[ \t>]*(?:(?:[-+*]|[0-9]{1,9}[.)])[ \t][ \t>]*)*/u;

function quoteCount(prefix: string, end = prefix.length): number {
  let depth = 0;
  for (let i = 0; i < end; i++) if (prefix[i] === ">") depth++;
  return depth;
}

function referenceKey(label: string, widths: readonly number[], minimumDepth?: number): string {
  let index = 0;
  let depth: number | undefined;
  const logical = label.replace(/(\r\n?|\n)([ \t>]*)/gu, (_, newline: string, indent: string) => {
    const width = widths[index++];
    // Only ASCII container characters can be consumed, so code points and UTF-16 units agree.
    requireThat(width !== undefined && width <= indent.length);
    if (minimumDepth !== undefined) {
      // A definition may inherit quotes on its opening line. Its continuation depth is fixed.
      const consumed = quoteCount(indent, width);
      depth ??= consumed;
      requireThat(consumed >= minimumDepth && consumed === depth);
    }
    return newline + indent.slice(width);
  });
  requireThat(index === widths.length);
  const key = logical.replace(coreSpaces, " ").replace(/^ | $/gu, "").toLowerCase().toUpperCase();
  requireThat(key.length > 0);
  return key;
}

function checkDestination(
  text: string, destination: Span, outer: Span, context: number | readonly number[],
): string {
  const angle = text[destination.start - 1] === "<";
  const start = destination.start - Number(angle);
  const end = destination.end + Number(angle);
  const inline = typeof context === "number";
  // Reference definitions also accept form feed between the destination and title.
  const space = inline ? /[ \t\r\n]/u : /[ \t\r\n\f]/u;
  const limit = outer.end - Number(inline);
  requireThat(start >= outer.start && end <= limit);
  const prefix = text.slice(outer.start, start);
  let label = "";
  if (inline) {
    const close = context;
    requireThat(prefix[close + 1] === "(" && /^[ \t]*(?:(?:\r\n?|\n)[ \t>]*)?$/u.test(prefix.slice(close + 2)));
  } else {
    // Definition ranges include the physical first line's quote and list markers.
    const opening = containers.exec(prefix)![0];
    const match = /^\[((?:[^\[\]\\]|\\[^\r\n])*)\]:[ \t]*(?:(?:\r\n?|\n)[ \t>]*)?$/u.exec(prefix.slice(opening.length));
    requireThat(match);
    label = referenceKey(match[1]!, context, quoteCount(opening));
  }
  const raw = text.slice(destination.start, destination.end);
  if (angle) requireThat(text[destination.end] === ">" && !/[<>\r\n]/u.test(raw));
  else {
    for (let i = 0; i < raw.length; i++) {
      if (raw[i] === "\\" && !inline) i++;
      else requireThat(!space.test(raw[i]!));
    }
  }
  requireThat(end === limit || space.test(text[end]!));
  return label;
}

// Check the claimed slices. Markdown destination escaping and entities belong to Core.
function validateToken(
  text: string, item: MarkdownResourceRequest, mark: Span, destination: Span,
  labels: ReadonlyMap<number, string>, checked: Set<number>,
): string {
  const token = text.slice(mark.start, mark.end);
  requireThat(!escaped(text, mark.start));
  if (item.syntax === "wiki") {
    const navigation = item.kind === "wiki_navigation";
    const prefix = navigation ? "[[" : "![[";
    const start = mark.start + prefix.length;
    const end = mark.end - 2;
    requireThat(token.startsWith(prefix) && token.endsWith("]]") && destination.end <= end &&
      destination.start === skipSpace(text, start, end) && !coreSpace.test(text[destination.end - 1]!) &&
      !item.target.startsWith("#") &&
      /^(?:[^|\]\\]|\\(?!\|)[^\r\n])+$/u.test(item.target) &&
      text.slice(destination.start, destination.end) === item.target);
    const tail = text.slice(skipSpace(text, destination.end, end), end);
    requireThat(!tail || tail.startsWith("|") || tail.startsWith("\\|"));
    if (navigation) {
      requireThat(text[mark.start - 1] !== "!" || escaped(text, mark.start - 1));
    } else {
      const image = /\.(?:png|jpe?g|gif|bmp|svg|webp|ico)$/u.test(item.target.split(/[?#]/u, 1)[0]!.toLowerCase());
      requireThat(image === (item.kind === "image"));
    }
  } else {
    requireThat(token.startsWith("![") && token.endsWith(item.syntax === "inline" ? ")" : "]"));
    const close = labelEnd(token, 1);
    if (item.syntax === "inline") {
      requireThat(destination.start >= mark.start + 4 && destination.end < mark.end);
      checkDestination(text, destination, mark, close);
    } else {
      const suffix = token.slice(close + 1);
      if (item.syntax === "shortcut") requireThat(!suffix);
      if (item.syntax === "collapsed") requireThat(suffix === "[]");
      if (item.syntax === "full") {
        requireThat(suffix.startsWith("[") && suffix.length > 2 && labelEnd(suffix, 0) === suffix.length - 1);
      }
      const label = item.syntax === "full" ? suffix.slice(1, -1) : token.slice(2, close);
      requireThat(referenceKey(label, item.reference_prefixes) === labels.get(destination.start));
    }
    // Uses of the same definition already have identical ranges and targets.
    if (item.definition_range) {
      if (checked.has(item.definition_range.start)) return token;
      checked.add(item.definition_range.start);
    }
    // Mirror Core's URI quoting once for literal paths. Leave escapes and entities to Core.
    const raw = text.slice(destination.start, destination.end);
    if (!/\\|&(?:#[0-9]{1,7}|#[xX][0-9a-fA-F]+|[^\t\n\f <&#;]{1,32});/u.test(raw)) {
      requireThat(raw.length <= 4096);
      const quoted = encodeURI(raw).replaceAll("%25", "%").replaceAll("'", "%27");
      requireThat(quoted === item.target);
    }
  }
  return token;
}

/** Parse a verified private artifact, comparing it with the accepted analysis plan and original snapshots. */
export async function parseMarkdownAnalysis(
  bytes: Uint8Array, source: VerifiedText, effectiveOptions: JsonObject, options: MarkdownAnalysisOptions,
): Promise<MarkdownAnalysis> {
  const { signal, sha256 } = options;
  signal?.throwIfAborted();
  requireThat(isBytes(bytes));
  requireThat(bytes.byteLength <= MARKDOWN_ANALYSIS_LIMIT_BYTES, "markdown_analysis_limit");
  const { artifact } = options;
  const expected = artifact?.sha256;
  requireThat(digest(expected) && artifact.size_bytes === bytes.byteLength);
  const parts = sourceSegments(source, options.parts ?? [source]);
  requireThat(source.size_bytes <= MARKDOWN_SOURCE_LIMIT_BYTES, "markdown_analysis_limit");
  const snapshot = new Uint8Array(bytes);
  let parsed: ReturnType<typeof readAnalysis>;
  try {
    parsed = readAnalysis(snapshot, source, parts, effectiveOptions);
  } catch (error) {
    if (error instanceof MarkdownError) throw error;
    throw new MarkdownError("invalid_markdown_analysis");
  }
  const analysis_sha256 = await sha256(snapshot);
  signal?.throwIfAborted();
  requireThat(analysis_sha256 === expected);
  const { report, ranges, labels } = parsed;
  const checked = new Set<number>();
  for (const [i, request] of report.requests.entries()) {
    const token = validateToken(source.text, request, ranges[2 * i]!, ranges[2 * i + 1]!, labels, checked);
    const hash = await sha256(encoder.encode(token));
    signal?.throwIfAborted();
    requireThat(hash === request.token_sha256, "markdown_source_mismatch");
  }
  const analysis = Object.freeze({ ...report, analysis_sha256 });
  verified.add(analysis);
  return analysis;
}

const imageTypes = new Set(["image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"]);

/** Bind each occurrence in order. Only the host knows whether a resolved note is a non-image embed. */
export function buildMarkdownBindings(
  analysis: MarkdownAnalysis, items: readonly MarkdownBinding[], linkedInputs: readonly InputHandle[],
): MarkdownBindings {
  const invalid = "invalid_markdown_bindings";
  requireThat(verified.has(analysis) && Array.isArray(items) && items.length === analysis.requests.length &&
    Array.isArray(linkedInputs) && linkedInputs.length <= 255, invalid);
  const linked = new Set<string>();
  const paths = new Set<string>();
  const used = new Set<string>();
  try {
    for (const raw of linkedInputs) {
      const handle = input(raw);
      requireThat(handle.role === "linked_resource" && handle.kind === "resource" && imageTypes.has(handle.media_type) &&
        handle.input_id !== analysis.source.input_id && !linked.has(handle.input_id) &&
        !paths.has(handle.logical_path), invalid);
      linked.add(handle.input_id);
      paths.add(handle.logical_path);
    }
    const result: MarkdownBinding[] = [];
    const { source, analysis_sha256 } = analysis;
    const base = { schema: bindingSchema, source, analysis_sha256 } as const;
    let size = encodeJsonObject({ ...base, items: [] }).length;
    for (const [i, request] of analysis.requests.entries()) {
      const value = object(items[i], "id", "input_id href status");
      const { id } = request;
      requireThat(value.id === id && Object.keys(value).length === 2, invalid);
      let item: MarkdownBinding;
      if (Object.hasOwn(value, "input_id")) {
        const { input_id } = value;
        requireThat(request.kind !== "wiki_navigation" && typeof input_id === "string" && linked.has(input_id), invalid);
        used.add(input_id);
        item = { id, input_id };
      } else if (Object.hasOwn(value, "href")) {
        const { href } = value;
        requireThat(request.kind === "wiki_navigation" && typeof href === "string" && isMarkdownNavigation(href), invalid);
        item = { id, href };
      } else {
        requireThat(request.kind === "wiki_embed" && value.status === "literal", invalid);
        item = { id, status: "literal" };
      }
      size += (i ? 1 : 0) + encodeJsonObject(item).length;
      requireThat(size <= MARKDOWN_BINDING_LIMIT_BYTES, "markdown_bindings_limit");
      result.push(Object.freeze(item));
    }
    requireThat(linked.size === used.size, invalid);
    return Object.freeze({ ...base, items: Object.freeze(result) });
  } catch (error) {
    if (error instanceof MarkdownError) throw error;
    throw new MarkdownError(invalid);
  }
}
