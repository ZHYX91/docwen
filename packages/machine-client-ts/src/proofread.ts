import { isBytes } from "./bytes.js";
// Adapted from DocWen Assistant and DocWen for OpenClaw, MIT, Copyright (c) 2026 ZhengYX.
import { fields, IDENTIFIER, isJsonObject } from "./bundle-metadata.js";
import { FrameError, parseJsonObject } from "./json.js";
import { sourceLengthFor, TextError } from "./text.js";
import type { TextOptions, VerifiedText } from "./text.js";
import type { InputHandle, JsonObject } from "./types.js";

export const PROOFREAD_REPORT_LIMIT_BYTES = 16 * 1024 * 1024;
const schema = "docwen.proofread_report.v2";
const locationContract = {
  id: "docwen.proofread-text-range", version: 1, coordinate_system: "unicode_code_point",
  offset_base: 0, line_base: 0, column_base: 0, range_end: "exclusive",
} as const;
const checks = ["symbol_pairing", "symbol_correction", "typos_rule", "sensitive_word"] as const;
export type ProofreadChecks = Readonly<Record<typeof checks[number], boolean>>;
const rules = {
  typo: ["typo", "typos_rule"],
  symbol: ["symbol_correct", "symbol_correction"],
  pairing: ["symbol_pair", "symbol_pairing"],
  sensitive: ["sensitive", "sensitive_word"],
} as const satisfies Record<string, readonly [string, keyof ProofreadChecks]>;

type Identity = Pick<InputHandle, "input_id" | "size_bytes" | "sha256">;
export type ProofreadSource = Identity & { readonly text: string };
export type ProofreadPosition = { readonly offset: number; readonly line: number; readonly column: number };
export type ProofreadFix = {
  readonly kind: "replace_text"; readonly replacement: string; readonly applicable: true;
};
type Rule = {
  [K in keyof typeof rules]: {
    readonly source: K;
    readonly rule_key: typeof rules[K][0];
    readonly fix?: K extends "typo" | "symbol" ? ProofreadFix : never;
  }
}[keyof typeof rules];
export type ProofreadIssue = Rule & {
  readonly range: { readonly start: ProofreadPosition; readonly end: ProofreadPosition };
  readonly matched_text: string;
  readonly error_text: string;
  readonly suggestion: string;
  readonly error_type: string;
};
export type ProofreadReport = {
  readonly schema: typeof schema;
  readonly file: string;
  readonly source: {
    readonly content_sha256: string;
    readonly encoding: "utf-8";
    readonly decode_errors: "replace";
  };
  readonly location_contract: typeof locationContract;
  readonly checks_enabled: ProofreadChecks;
  readonly issues: readonly ProofreadIssue[];
  readonly summary: Readonly<Partial<Record<Rule["rule_key"], number>>>;
};

export class ProofreadError extends Error {
  constructor(readonly code: "invalid_proofread_report" | "proofread_source_mismatch" | "proofread_report_limit") {
    super(code);
    this.name = "ProofreadError";
  }
}

const snapshots = new WeakSet<ProofreadSource>();
const decoder = new TextDecoder("utf-8", { ignoreBOM: true });

/** Only the report source uses replacement decoding. Hash original bytes, including a leading BOM. */
export async function verifyProofreadSource(
  input: Identity, rawBytes: Uint8Array, options: TextOptions,
): Promise<ProofreadSource> {
  const { input_id, size_bytes, sha256 } = input;
  const { maxBytes, signal } = options;
  signal?.throwIfAborted();
  if (typeof input_id !== "string" || input_id.length > 128 || !IDENTIFIER.test(input_id) ||
      !Number.isSafeInteger(size_bytes) || size_bytes < 0 ||
      typeof sha256 !== "string" || !/^[0-9a-f]{64}$/u.test(sha256)) {
    throw new TextError("source_identity");
  }
  if (!Number.isSafeInteger(maxBytes) || maxBytes < 0 || size_bytes > maxBytes) {
    throw new TextError("source_limit");
  }
  if (!isBytes(rawBytes) || rawBytes.byteLength !== size_bytes) throw new TextError("source_identity");
  const bytes = new Uint8Array(rawBytes);
  const text = decoder.decode(bytes);
  const actual = await options.sha256(bytes);
  signal?.throwIfAborted();
  if (actual !== sha256) throw new TextError("source_identity");
  const source = Object.freeze({ input_id, size_bytes, sha256, text });
  snapshots.add(source);
  return source;
}

function invalid(): ProofreadError {
  return new ProofreadError("invalid_proofread_report");
}

function check(condition: unknown): asserts condition {
  if (!condition) throw invalid();
}

function record(value: unknown, required: string[], optional: string[] = []): JsonObject {
  return fields(value, required, optional, "proofread", invalid);
}

function position(value: unknown): ProofreadPosition {
  const point = record(value, ["offset", "line", "column"]);
  for (const n of Object.values(point)) check(typeof n === "number" && Number.isSafeInteger(n) && n >= 0);
  return point as ProofreadPosition;
}

function validateIssue(raw: unknown, enabled: JsonObject): ProofreadIssue {
  const item = record(raw, [
    "range", "matched_text", "error_text", "suggestion", "error_type", "source", "rule_key",
  ], ["fix"]);
  const range = record(item.range, ["start", "end"]);
  check(position(range.start).offset < position(range.end).offset);
  check(typeof item.matched_text === "string" && item.matched_text.length > 0 &&
    item.error_text === item.matched_text && typeof item.suggestion === "string" && typeof item.error_type === "string");
  check(typeof item.source === "string" && Object.hasOwn(rules, item.source));
  const [rule, flag] = rules[item.source as keyof typeof rules];
  check(item.rule_key === rule && enabled[flag] === true);
  if (Object.hasOwn(item, "fix")) {
    check(item.source === "typo" || item.source === "symbol");
    const fix = record(item.fix, ["kind", "replacement", "applicable"]);
    check(fix.kind === "replace_text" && typeof fix.replacement === "string" && fix.applicable === true);
  }
  return item as ProofreadIssue;
}

// Overlapping findings and arbitrary rule order are valid. Scan only to the last
// requested endpoint, keeping no per-character index for a large Markdown source.
function validateLocations(text: string, issues: readonly ProofreadIssue[]): void {
  const points = issues.flatMap(({ range }) => [range.start, range.end]);
  const offsets = new Map<number, number>();
  let offset = 0;
  let unit = 0;
  let line = 0;
  let column = 0;
  for (const point of points.sort((a, b) => a.offset - b.offset)) {
    while (offset < point.offset) {
      check(unit < text.length);
      const scalar = text.codePointAt(unit)!;
      unit += scalar > 0xffff ? 2 : 1;
      offset++;
      // The position between CR and LF still belongs to the preceding line.
      if (scalar === 10 || (scalar === 13 && text.charCodeAt(unit) !== 10)) {
        line++;
        column = 0;
      } else {
        column++;
      }
    }
    check(line === point.line && column === point.column);
    offsets.set(offset, unit);
  }
  for (const item of issues) {
    const start = offsets.get(item.range.start.offset)!;
    const end = offsets.get(item.range.end.offset)!;
    check(end - start === item.matched_text.length && text.startsWith(item.matched_text, start));
  }
}

/** Read only verified staged bytes. Pass the matching source snapshot and known check flags
 * (without the Machine option prefix "enable_"). Findings never authorize an automatic edit. */
export function parseProofreadReport(
  bytes: Uint8Array, source: VerifiedText | ProofreadSource, expectedChecks: Partial<ProofreadChecks> = {},
): ProofreadReport {
  if (!snapshots.has(source)) {
    if (!source || typeof source !== "object" || !("codePoints" in source)) throw new TextError("source_identity");
    sourceLengthFor([source]);
  }
  check(isBytes(bytes));
  if (bytes.byteLength > PROOFREAD_REPORT_LIMIT_BYTES) throw new ProofreadError("proofread_report_limit");
  let report: JsonObject;
  try {
    report = parseJsonObject(bytes);
  } catch (error) {
    if (error instanceof FrameError) throw invalid();
    throw error;
  }
  record(report, ["schema", "file", "source", "location_contract", "checks_enabled", "issues", "summary"]);
  check(report.schema === schema && typeof report.file === "string" && report.file.length > 0);
  const identity = record(report.source, ["content_sha256", "encoding", "decode_errors"]);
  check(identity.encoding === "utf-8" && identity.decode_errors === "replace" &&
    typeof identity.content_sha256 === "string" && /^[0-9a-f]{64}$/u.test(identity.content_sha256));
  if (identity.content_sha256 !== source.sha256) throw new ProofreadError("proofread_source_mismatch");
  const location = record(report.location_contract, Object.keys(locationContract));
  for (const [key, value] of Object.entries(locationContract)) check(location[key] === value);
  const enabled = record(report.checks_enabled, [...checks]);
  for (const key of checks) check(typeof enabled[key] === "boolean");
  record(expectedChecks, [], [...checks]);
  for (const [key, value] of Object.entries(expectedChecks)) check(enabled[key] === value);

  check(Array.isArray(report.issues) && isJsonObject(report.summary));
  const counts = new Map<string, number>();
  for (const raw of report.issues) {
    const { rule_key } = validateIssue(raw, enabled);
    counts.set(rule_key, (counts.get(rule_key) ?? 0) + 1);
  }
  check(Object.keys(report.summary).length === counts.size);
  for (const [key, count] of counts) check(Object.hasOwn(report.summary, key) && report.summary[key] === count);
  const result = report as ProofreadReport;
  validateLocations(source.text, result.issues);
  return result;
}
