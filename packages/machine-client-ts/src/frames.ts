import { encodeJsonObject, FrameError, MAX_MESSAGE_BYTES, parseJsonObject } from "./json.js";
import type { JsonObject } from "./types.js";

export const MAX_HEADER_BYTES = 64;
const header = /^Content-Length: ([1-9][0-9]*)\r\n\r\n$/u;
const encoder = new TextEncoder();

export function encodeFrame(message: JsonObject): Uint8Array {
  const body = encodeJsonObject(message);
  const prefix = encoder.encode("Content-Length: " + body.length + "\r\n\r\n");
  const frame = new Uint8Array(prefix.length + body.length);
  frame.set(prefix);
  frame.set(body, prefix.length);
  return frame;
}

/** Pull one frame at a time. The caller must drain the stream to check clean EOF. */
export async function* decodeFrames(source: AsyncIterable<Uint8Array>): AsyncGenerator<JsonObject> {
  let prefix = "";
  let body: Uint8Array | undefined;
  let received = 0;
  for await (const chunk of source) {
    let offset = 0;
    while (offset < chunk.length) {
      if (!body) {
        prefix += String.fromCharCode(chunk[offset++]!);
        if (prefix.length > MAX_HEADER_BYTES) throw new FrameError("frame_header_too_large");
        if (prefix.endsWith("\n\n")) throw new FrameError("invalid_frame_header");
        if (!prefix.endsWith("\r\n\r\n")) continue;
        const match = header.exec(prefix);
        if (!match) throw new FrameError("invalid_frame_header");
        const length = Number(match[1]);
        if (length > MAX_MESSAGE_BYTES) throw new FrameError("frame_too_large");
        prefix = "";
        body = new Uint8Array(length);
        received = 0;
      }
      const count = Math.min(body.length - received, chunk.length - offset);
      body.set(chunk.subarray(offset, offset + count), received);
      received += count;
      offset += count;
      if (received === body.length) {
        const message = parseJsonObject(body);
        body = undefined;
        yield message;
      }
    }
  }
  if (prefix) throw new FrameError("frame_header_truncated");
  if (body) throw new FrameError("frame_length_mismatch");
}

/** Search an already bounded stderr buffer, including frames interleaved with logs. */
export function containsMachineFrame(bytes: Uint8Array): boolean {
  const pattern = /Content-Length: ([1-9][0-9]*)\r\n\r\n/gu;
  // Latin-1 keeps byte offsets intact even if nearby log text is not UTF-8.
  const text = new TextDecoder("latin1").decode(bytes);
  let start = 0;
  let end = 0;
  function complete(limit: number): boolean {
    // A raw CRLF CRLF header cannot occur inside JSON text. Avoid overlapping parses.
    if (!end || end > limit) return false;
    try {
      return parseJsonObject(bytes.subarray(start, end)).jsonrpc === "2.0";
    } catch (error) {
      if (!(error instanceof FrameError)) throw error;
      return false;
    }
  }
  for (const match of text.matchAll(pattern)) {
    if (complete(match.index)) return true;
    start = match.index + match[0].length;
    const length = Number(match[1]);
    end = length <= MAX_MESSAGE_BYTES ? start + length : 0;
  }
  return complete(bytes.length);
}
