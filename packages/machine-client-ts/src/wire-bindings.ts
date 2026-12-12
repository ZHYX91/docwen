import type { SegmentEvidence } from "./session-errors.js";
import { isMarkdownNavigation } from "./markdown-navigation.js";
import { encodeJsonObject } from "./json.js";
import type { InputHandle, JsonObject } from "./types.js";
import { analyze, bound } from "./wire-options.js";
import { array, check, equal, identifier, object, text, uint } from "./wire-values.js";

const digest = /^[0-9a-f]{64}$/u;

// This layer checks only facts available on the wire. The source owner must
// verify segment bytes, occurrence kinds and resolved targets before reading files.
export function validateBindings(id: string, options: JsonObject, inputs: readonly InputHandle[]): void {
  if (id !== analyze && id !== bound) return;
  const source = inputs.find(item => item.role === "source");
  check(source && source.size_bytes <= 32 * 1024 * 1024);
  const segments = array(options.source_segments, 1);
  check(segments.length <= 256);
  let start = 0;
  for (const [i, value] of segments.entries()) {
    const segment = object(value, "id range sha256");
    const range = object(segment.range, "start end");
    check(segment.id === "s" + (i + 1) && range.start === start && digest.test(text(segment.sha256)));
    const end = uint(range.end, start);
    check(end <= source.size_bytes);
    if (segments.length === 1) check(segment.sha256 === source.sha256);
    start = end + 2;
  }
  const length = start - 2;
  check(length * 4 >= source.size_bytes);
  if (id === analyze) return;

  const bindings = object(options.resource_bindings, "schema source analysis_sha256 items");
  check(bindings.schema === "docwen.markdown_resource_bindings.v1" && digest.test(text(bindings.analysis_sha256)));
  check(equal(bindings.source, {
    input_id: source.input_id, sha256: source.sha256, encoding: "utf-8",
    coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive",
  }));
  const items = array(bindings.items);
  check(items.length <= 16384 && encodeJsonObject(bindings).length <= 4 * 1024 * 1024);
  const linked = new Set(inputs.filter(item => item.role === "linked_resource").map(item => item.input_id));
  const referenced = new Set<string>();
  for (const [i, value] of items.entries()) {
    const item = object(value, "id", "input_id href status");
    check(item.id === "r" + (i + 1) && Object.keys(item).length === 2);
    if (item.input_id !== undefined) {
      const key = identifier(item.input_id);
      check(linked.has(key));
      referenced.add(key);
    } else if (item.href !== undefined) {
      check(isMarkdownNavigation(text(item.href, 1, 4096)));
    } else {
      check(item.status === "literal");
    }
  }
  check(referenced.size === linked.size);
}

// Only project source locations authenticated against this exact plan. Never expose raw remote details.
export function segmentEvidence(
  error: JsonObject | undefined, params: JsonObject, sourceLength?: (input: InputHandle) => number,
): SegmentEvidence | undefined {
  if (!error?.details || !sourceLength || error.category !== "invalid_request" ||
      (params.capability_id !== analyze && params.capability_id !== bound)) return;
  const count = error.code === "segment_unclosed_fence" ? 1 :
    error.code === "segment_duplicate_tag" || error.code === "segment_duplicate_source_id" ? 2 : 0;
  if (!count) return;
  const details = object(error.details);
  if (Object.keys(details).length === 0) return;
  object(details, "source locations");
  const source = (params.inputs as readonly InputHandle[]).find(input => input.role === "source");
  check(source);
  const identity = Object.freeze({
    input_id: source.input_id, sha256: source.sha256, encoding: "utf-8", coordinate_system: "unicode_code_point",
    offset_base: 0, range_end: "exclusive",
  } as const);
  check(equal(details.source, identity));
  const length = uint(sourceLength(source));
  const segments = array(object(params.options).source_segments, 1).map(value => object(value));
  check(length <= source.size_bytes && object(segments.at(-1)!.range).end === length);
  const locations = array(details.locations);
  check(locations.length === count);
  return Object.freeze({ source: identity, locations: Object.freeze(locations.map(value => {
    const item = object(value, "segment_id range");
    const segment_id = identifier(item.segment_id);
    const segment = segments.find(candidate => candidate.id === segment_id);
    check(segment);
    const outside = object(segment.range);
    const range = object(item.range, "start end");
    const start = uint(range.start, uint(outside.start));
    const end = uint(range.end, start + 1);
    check(end <= uint(outside.end));
    return Object.freeze({ segment_id, range: Object.freeze({ start, end }) });
  })) });
}
