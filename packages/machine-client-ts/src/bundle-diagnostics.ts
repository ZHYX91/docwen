import { fields, IDENTIFIER } from "./bundle-metadata.js";
import type { Diagnostic, InputHandle, JsonObject, SessionOptions, Span } from "./types.js";

function invalid(): Error {
  return Object.assign(new Error("Invalid Machine diagnostic."), { code: "invalid_diagnostic" });
}

function check(condition: unknown): asserts condition {
  if (!condition) throw invalid();
}

function record(raw: unknown, required: string[], optional: string[] = []): JsonObject {
  return fields(raw, required, optional, "diagnostic", invalid);
}

function identifier(value: unknown): value is string {
  return typeof value === "string" && value.length <= 128 && IDENTIFIER.test(value);
}

function span(raw: unknown, length: number, insertion = false): Span {
  const { start, end } = record(raw, ["start", "end"]);
  check(typeof start === "number" && typeof end === "number" &&
    Number.isSafeInteger(start) && Number.isSafeInteger(end) &&
    start >= 0 && (insertion ? start <= end : start < end) && end <= length);
  return { start, end };
}

// The generic Machine envelope is extensible. Markdown evidence uses a
// closed vocabulary, including four renderer warnings without rewrites.
const markdownErrors = new Map<string, string | null>([
  ["anchor.dangling", null],
  ["anchor.duplicate", "rename_anchor"],
  ["anchor.invalid_id", "rename_anchor"],
  ["caption.content_required", null],
  ["caption.object_mismatch", null],
  ["caption.empty_equation_target_required", "add_semantic_id"],
  ["cross_reference.missing", "add_semantic_id"],
  ["cross_reference.ambiguous", null],
  ["cross_reference.non_semantic_target", "move_anchor_to_declaration"],
]);
const markdownWarnings = new Set([
  "cross_reference.alias_stale", "image.reference_missing", "image.animation_first_frame",
  "navigation.unresolved", "embed.literal",
]);

function markdownFix(item: JsonObject): string | undefined {
  const prefix = "docwen.markdown.";
  if (typeof item.code !== "string" || !item.code.startsWith(prefix)) return undefined;
  const code = item.code.slice(prefix.length);
  if (markdownWarnings.has(code)) {
    check(item.severity === "warning");
    return undefined;
  }
  const fix = markdownErrors.get(code);
  check(fix !== undefined && item.severity === "error");
  return fix === null ? undefined : prefix + "fix." + fix;
}

function evidence(item: JsonObject, length: number): void {
  span(item.range, length);
  const related = item.related_ranges === undefined ? [] : item.related_ranges;
  check(Array.isArray(related) && related.length <= 16);
  for (const range of related) span(range, length);
  const fixes = item.fixes === undefined ? [] : item.fixes;
  check(Array.isArray(fixes) && fixes.length <= 8);
  const permittedFix = markdownFix(item);
  const seen = new Set<string>();
  for (const raw of fixes) {
    const { fix_id, edits } = record(raw, ["fix_id", "edits"]);
    check(identifier(fix_id) && !seen.has(fix_id));
    if (String(item.code).startsWith("docwen.markdown.") || fix_id.startsWith("docwen.markdown.")) {
      check(fix_id === permittedFix);
    }
    seen.add(fix_id);
    check(Array.isArray(edits) && edits.length >= 1 && edits.length <= 16);
    let previousEnd = 0;
    for (const edit of edits) {
      const { range, replacement } = record(edit, ["range", "replacement"]);
      check(typeof replacement === "string" && replacement.length <= 8192 && [...replacement].length <= 4096);
      const next = span(range, length, true);
      check(next.start !== next.end || replacement.length > 0);
      check(next.start >= previousEnd);
      previousEnd = next.end;
    }
  }
}

const sourceFields = ["evidence_schema", "source", "range", "related_ranges", "fixes"];

/** Wire validation may precede correlation. Terminals always supply verifiedLength. */
export function diagnostics(
  value: unknown,
  inputs?: readonly InputHandle[],
  artifactIds?: ReadonlySet<string>,
  verifiedLength?: SessionOptions["sourceLength"],
): readonly Diagnostic[] {
  check(Array.isArray(value));
  const byId = inputs && new Map(inputs.map(input => [input.input_id, input]));
  const lengths = new Map<string, number>();
  for (const raw of value) {
    const item = record(raw, ["severity", "code", "message"], ["artifact_id", ...sourceFields]);
    check(item.severity === "warning" || item.severity === "info" || item.severity === "error");
    check(identifier(item.code) && typeof item.message === "string" && item.message.length > 0 &&
      item.message.length <= 8192 && [...item.message].length <= 4096);
    if (item.artifact_id !== undefined) check(identifier(item.artifact_id) && artifactIds?.has(item.artifact_id));
    if (!sourceFields.some(key => Object.hasOwn(item, key))) {
      check(!item.code.startsWith("docwen.markdown."));
      continue;
    }
    check(item.artifact_id === undefined && item.evidence_schema === "docwen.machine.diagnostic_evidence.v1");
    const source = record(item.source, [
      "input_id", "sha256", "encoding", "coordinate_system", "offset_base", "range_end",
    ]);
    check(identifier(source.input_id) && typeof source.sha256 === "string" && /^[0-9a-f]{64}$/u.test(source.sha256) &&
      source.encoding === "utf-8" && source.coordinate_system === "unicode_code_point" &&
      source.offset_base === 0 && source.range_end === "exclusive");
    let length = Number.MAX_SAFE_INTEGER;
    if (byId) {
      const input = byId.get(source.input_id);
      check(input && input.sha256 === source.sha256);
      length = lengths.get(input.input_id) ?? (verifiedLength ? verifiedLength(input) : input.size_bytes);
      check(Number.isSafeInteger(length) && length >= 0 && length <= input.size_bytes);
      lengths.set(input.input_id, length);
    }
    evidence(item, length);
  }
  return value;
}
