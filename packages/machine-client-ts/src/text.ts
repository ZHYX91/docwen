import { isBytes } from "./bytes.js";
import { diagnostics } from "./bundle-diagnostics.js";
import { IDENTIFIER } from "./bundle-metadata.js";
import type { Diagnostic, InputHandle, Span } from "./types.js";

type TextIdentity = Pick<InputHandle, "input_id" | "size_bytes" | "sha256">;

export type VerifiedText = TextIdentity & {
  readonly text: string;
  readonly codePoints: number;
};
export type TextOptions = {
  readonly maxBytes: number;
  readonly sha256: (bytes: Uint8Array) => string | Promise<string>;
  readonly signal?: AbortSignal;
};
export type SourceSegment = {
  readonly id: string;
  readonly range: Span;
  readonly sha256: string;
};
export type Utf16Diagnostic = Pick<Diagnostic, "code" | "severity" | "message"> & {
  readonly inputId: string;
  readonly sha256: string;
  readonly range: Span;
  readonly relatedRanges: readonly Span[];
  readonly fixes: readonly {
    readonly id: string;
    readonly edits: readonly { readonly range: Span; readonly replacement: string }[];
  }[];
};

export class TextError extends Error {
  constructor(readonly code: "source_identity" | "source_limit" | "source_encoding"
    | "source_range" | "source_segments" | "invalid_diagnostic") {
    super(code);
    this.name = "TextError";
  }
}

const snapshots = new WeakSet<VerifiedText>();
const encoder = new TextEncoder();
// Preserve a leading U+FEFF in the source and its code point coordinates.
const decoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });

function requireSnapshot(source: VerifiedText): void {
  if (!snapshots.has(source)) throw new TextError("source_identity");
}

function countScalars(text: string): number {
  let count = text.length;
  for (let i = 0; i < text.length; i++) {
    const unit = text.charCodeAt(i);
    if (unit < 0xd800 || unit > 0xdfff) continue;
    const next = text.charCodeAt(++i);
    if (unit >= 0xdc00 || !(next >= 0xdc00 && next <= 0xdfff)) {
      throw new TextError("source_encoding");
    }
    count--;
  }
  return count;
}

/** Capture a private copy before hashing, including for Buffer views and asynchronous hosts. */
export async function verifyText(
  input: TextIdentity, data: Uint8Array | string, options: TextOptions,
): Promise<VerifiedText> {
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

  let bytes: Uint8Array;
  let text: string;
  let codePoints: number;
  if (typeof data === "string") {
    if (data.length > size_bytes || size_bytes > data.length * 3) throw new TextError("source_identity");
    codePoints = countScalars(data); // Reject lone surrogates before TextEncoder replaces them.
    text = data;
    bytes = new Uint8Array(size_bytes);
    const { read, written } = encoder.encodeInto(text, bytes);
    if (read !== text.length || written !== size_bytes) throw new TextError("source_identity");
  } else {
    if (!isBytes(data) || data.byteLength !== size_bytes) throw new TextError("source_identity");
    bytes = new Uint8Array(data);
    try {
      text = decoder.decode(bytes);
    } catch {
      throw new TextError("source_encoding");
    }
    codePoints = countScalars(text);
  }
  const actual = await options.sha256(bytes);
  signal?.throwIfAborted();
  if (actual !== sha256) throw new TextError("source_identity");
  const snapshot = Object.freeze({ input_id, size_bytes, sha256, text, codePoints });
  snapshots.add(snapshot);
  return snapshot;
}

/** Supply this callback as SessionOptions.sourceLength. Never infer text length from byte size. */
export function sourceLengthFor(sources: readonly VerifiedText[]): (input: TextIdentity) => number {
  const byId = new Map<string, VerifiedText>();
  for (const source of sources) {
    requireSnapshot(source);
    if (byId.has(source.input_id)) throw new TextError("source_identity");
    byId.set(source.input_id, source);
  }
  return input => {
    const source = byId.get(input.input_id);
    if (!source || source.sha256 !== input.sha256 || source.size_bytes !== input.size_bytes) {
      throw new TextError("source_identity");
    }
    return source.codePoints;
  };
}

/** Build the ordered Machine segment table without searching for delimiters inside notes. */
export function sourceSegments(
  source: VerifiedText, parts: readonly VerifiedText[] = [source],
): readonly SourceSegment[] {
  requireSnapshot(source);
  if (parts.length === 0 || parts.length > 256) throw new TextError("source_segments");
  const result: SourceSegment[] = [];
  let start = 0;
  let offset = 0;
  for (const part of parts) {
    requireSnapshot(part);
    if (result.length) {
      if (!source.text.startsWith("\n\n", offset)) throw new TextError("source_segments");
      start += 2;
      offset += 2;
    }
    if (!source.text.startsWith(part.text, offset)) throw new TextError("source_segments");
    const end = start + part.codePoints;
    result.push(Object.freeze({
      id: "s" + (result.length + 1), range: Object.freeze({ start, end }), sha256: part.sha256,
    }));
    offset += part.text.length;
    start = end;
  }
  if (offset !== source.text.length) throw new TextError("source_segments");
  return Object.freeze(result);
}

/** Convert zero-based half-open code point spans in one scan, retaining only requested endpoints. */
export function toUtf16Ranges(source: VerifiedText, spans: readonly Span[]): readonly Span[] {
  requireSnapshot(source);
  const offsets = new Map<number, number>();
  const result: { start: number; end: number }[] = [];
  for (const { start, end } of spans) {
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) ||
        start < 0 || end < start || end > source.codePoints) {
      throw new TextError("source_range");
    }
    offsets.set(start, start);
    offsets.set(end, end);
    result.push({ start, end });
  }
  if (source.text.length !== source.codePoints) {
    let cp = 0;
    let unit = 0;
    for (const target of [...offsets.keys()].sort((a, b) => a - b)) {
      while (cp < target) {
        unit += source.text.codePointAt(unit)! > 0xffff ? 2 : 1;
        cp++;
      }
      offsets.set(target, unit);
    }
  }
  for (const range of result) {
    range.start = offsets.get(range.start)!;
    range.end = offsets.get(range.end)!;
    Object.freeze(range);
  }
  return Object.freeze(result);
}

/** Map source-backed evidence only. Wire coordinates remain untouched and edits are never applied. */
export function toUtf16Diagnostics(
  source: VerifiedText, items: readonly Diagnostic[],
): readonly Utf16Diagnostic[] {
  requireSnapshot(source);
  const validated = diagnostics(items);
  const spans: Span[] = [];
  for (const item of validated) {
    if (!item.range || item.source?.input_id !== source.input_id || item.source.sha256 !== source.sha256) {
      throw new TextError("source_identity");
    }
    spans.push(item.range, ...item.related_ranges ?? []);
    for (const fix of item.fixes ?? []) {
      for (const edit of fix.edits) {
        if (/[\uD800-\uDFFF]/u.test(edit.replacement)) throw new TextError("invalid_diagnostic");
        spans.push(edit.range);
      }
    }
  }
  const ranges = toUtf16Ranges(source, spans);
  let i = 0;
  return Object.freeze(validated.map(item => Object.freeze({
    inputId: source.input_id, sha256: source.sha256,
    severity: item.severity, code: item.code, message: item.message,
    range: ranges[i++]!,
    relatedRanges: Object.freeze((item.related_ranges ?? []).map(() => ranges[i++]!)),
    fixes: Object.freeze((item.fixes ?? []).map(fix => Object.freeze({
      id: fix.fix_id,
      edits: Object.freeze(fix.edits.map(edit => Object.freeze({
        range: ranges[i++]!, replacement: edit.replacement,
      }))),
    }))),
  })));
}
