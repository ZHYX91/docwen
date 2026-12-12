import type { JsonObject, JsonValue } from "./types.js";

export const MAX_MESSAGE_BYTES = 16 * 1024 * 1024;
const MAX_DEPTH = 128;

export type FrameErrorCode =
  | "invalid_frame_header" | "frame_header_too_large" | "frame_header_truncated"
  | "frame_too_large" | "frame_length_mismatch" | "invalid_frame_payload"
  | "duplicate_key" | "invalid_unicode" | "number_out_of_range" | "depth_limit";

/** Do not put input bytes, keys or native parser messages in a diagnostic. */
export class FrameError extends Error {
  constructor(readonly code: FrameErrorCode) {
    super(code);
    this.name = "FrameError";
  }
}

function invalid(): never {
  throw new FrameError("invalid_frame_payload");
}

function scalar(text: string): string {
  // In Unicode mode a valid surrogate pair is one non-surrogate code point.
  if (/[\uD800-\uDFFF]/u.test(text)) throw new FrameError("invalid_unicode");
  return text;
}

function checkedNumber(value: number): number {
  if (!Number.isFinite(value) || (Number.isInteger(value) && !Number.isSafeInteger(value))) {
    throw new FrameError("number_out_of_range");
  }
  return value;
}

function parseNumber(token: string): number {
  const value = checkedNumber(Number(token));
  // Never allow a fractional wire token to round to an integer ID, index or zero.
  if (Number.isInteger(value) && /[.eE]/u.test(token)) {
    const [mantissa = "", exponent = "0"] = token.split(/[eE]/u);
    const dot = mantissa.indexOf(".");
    const decimals = dot < 0 ? 0 : mantissa.length - dot - 1;
    const digits = mantissa.replace(".", "").replace("-", "");
    let end = digits.length;
    while (end && digits[end - 1] === "0") end--;
    if (end && decimals - Number(exponent) > digits.length - end) {
      throw new FrameError("number_out_of_range");
    }
  }
  return value;
}

const decoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
const encoder = new TextEncoder();

/** Decode a single UTF-8 object. Validate keys before inserting them at every depth. */
export function parseJsonObject(bytes: Uint8Array): JsonObject {
  return decodeObject(bytes, parseNumber);
}

// For stderr we only need the envelope. Never coerce a peer's large integer
// into a rounded value or expose the placeholder to protocol consumers.
export function hasRpcEnvelope(bytes: Uint8Array): boolean {
  return decodeObject(bytes, () => null).jsonrpc === "2.0";
}

/** Analysis offsets and prefix lengths must be unsigned integers on the wire, before rounding. */
export function parseUnsignedIntegerObject(bytes: Uint8Array): JsonObject {
  return decodeObject(bytes, token => {
    if (!/^[0-9]+$/u.test(token)) invalid();
    return checkedNumber(Number(token));
  });
}

function decodeObject(bytes: Uint8Array, readNumber: (token: string) => number | null): JsonObject {
  if (bytes.length > MAX_MESSAGE_BYTES) throw new FrameError("frame_too_large");
  let text: string;
  try {
    text = decoder.decode(bytes);
  } catch {
    throw new FrameError("invalid_unicode");
  }
  let i = 0;
  const number = /-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?/y;

  function whitespace(): void {
    while (text[i] === " " || text[i] === "\t" || text[i] === "\r" || text[i] === "\n") i++;
  }

  function string(): string {
    const start = i;
    if (text[i++] !== '"') invalid();
    while (i < text.length) {
      const ch = text[i++];
      if (ch === "\\") i++;
      if (ch === '"') {
        let result: string;
        try {
          result = JSON.parse(text.slice(start, i)) as string;
        } catch {
          invalid();
        }
        return scalar(result);
      }
    }
    invalid();
  }

  function value(depth: number): JsonValue {
    whitespace();
    const ch = text[i];
    if (ch === '"') return string();
    if (ch === "{" || ch === "[") {
      if (depth >= MAX_DEPTH) throw new FrameError("depth_limit");
      i++;
      whitespace();
      if (ch === "[") {
        const items: JsonValue[] = [];
        if (text[i] !== "]") {
          for (;;) {
            items.push(value(depth + 1));
            whitespace();
            if (text[i] !== ",") break;
            i++;
          }
        }
        if (text[i++] !== "]") invalid();
        return Object.freeze(items);
      }

      const fields: Record<string, JsonValue> = {};
      if (text[i] !== "}") {
        for (;;) {
          const key = string();
          if (Object.hasOwn(fields, key)) throw new FrameError("duplicate_key");
          whitespace();
          if (text[i++] !== ":") invalid();
          // Even "__proto__" is just an own data property.
          Object.defineProperty(fields, key, { value: value(depth + 1), enumerable: true });
          whitespace();
          if (text[i] !== ",") break;
          i++;
          whitespace();
        }
      }
      if (text[i++] !== "}") invalid();
      return Object.freeze(fields);
    }

    if (text.startsWith("true", i)) { i += 4; return true; }
    if (text.startsWith("false", i)) { i += 5; return false; }
    if (text.startsWith("null", i)) { i += 4; return null; }
    number.lastIndex = i;
    const match = number.exec(text);
    if (!match) invalid();
    i = number.lastIndex;
    return readNumber(match[0]);
  }

  whitespace();
  if (text[i] !== "{") invalid();
  const result = value(0) as JsonObject;
  whitespace();
  if (i !== text.length) invalid();
  return result;
}

/** Encode only plain data. JSON.stringify alone silently drops values or calls toJSON. */
export function encodeJsonObject(message: JsonObject): Uint8Array {
  const active = new Set<object>();
  let remaining = MAX_MESSAGE_BYTES;

  function spend(count: number): void {
    remaining -= count;
    if (remaining < 0) throw new FrameError("frame_too_large");
  }

  function quote(text: string): string {
    if (text.length + 2 > remaining) throw new FrameError("frame_too_large");
    const quoted = JSON.stringify(scalar(text));
    spend(encoder.encode(quoted).length);
    return quoted;
  }

  function write(item: unknown): string {
    if (typeof item === "string") return quote(item);
    if (typeof item === "number") checkedNumber(item);
    if (item === null || typeof item === "boolean" || typeof item === "number") {
      const literal = JSON.stringify(item);
      spend(literal.length);
      return literal;
    }
    if (typeof item !== "object" || active.has(item)) invalid();
    if (active.size >= MAX_DEPTH) throw new FrameError("depth_limit");
    active.add(item);
    spend(2);
    const array = Array.isArray(item);
    const proto: unknown = Object.getPrototypeOf(item);
    if (!array && proto !== null && proto !== Object.prototype) invalid();
    const keys = Reflect.ownKeys(item);
    const parts: string[] = [];
    for (const key of keys) {
      if (typeof key !== "string") invalid();
      if (array && key === "length") continue;
      if (array && key !== String(parts.length)) invalid();
      const field = Object.getOwnPropertyDescriptor(item, key);
      if (!field?.enumerable || !("value" in field)) invalid();
      if (parts.length) spend(1);
      if (!array) spend(1);
      const prefix = array ? "" : quote(key) + ":";
      parts.push(prefix + write(field.value));
    }
    if (array && parts.length !== item.length) invalid();
    active.delete(item);
    return (array ? "[" : "{") + parts.join(",") + (array ? "]" : "}");
  }

  if (message === null || typeof message !== "object" || Array.isArray(message)) invalid();
  return encoder.encode(write(message));
}
