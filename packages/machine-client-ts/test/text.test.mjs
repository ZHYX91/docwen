import { createHash } from "node:crypto";
import assert from "node:assert/strict";
import test from "node:test";
import {
  sourceLengthFor, sourceSegments, TextError, toUtf16Diagnostics, toUtf16Ranges, verifyText,
} from "../dist/text.js";

const bytes = text => new TextEncoder().encode(text);
const digest = data => createHash("sha256").update(data).digest("hex");
const options = { maxBytes: 32 * 1024 * 1024, sha256: digest };
const identity = (data, input_id = "doc") => ({
  input_id, size_bytes: data.length, sha256: digest(data),
});
const snapshot = (text, id) => verifyText(identity(bytes(text), id), text, options);
const span = (start, end) => ({ start, end });
const failure = code => error => error instanceof TextError && error.code === code;

test("hash exactly the supplied view, preserving BOM, CRLF, combining marks and astral text", async () => {
  const raw = "\ufeffA😀e\u0301\r\nB";
  const view = Buffer.from("!" + raw + "?").subarray(1, -1);
  const input = identity(view);
  const source = await verifyText(input, view, options);
  assert.equal(source.text, raw);
  assert.equal(source.sha256, digest(Buffer.from(raw)));
  assert.equal(source.size_bytes, 14);
  assert.equal(source.codePoints, 8);
  assert.ok(Object.isFrozen(source));
  assert.deepEqual(source, await verifyText(input, raw, options));
  for (const altered of [raw.slice(1), raw.replace("\r\n", "\n"), raw.normalize("NFC"), raw.replace("A", "B")]) {
    await assert.rejects(verifyText(input, altered, options), failure("source_identity"));
  }
});

test("freeze input identity and raw bytes before calling an asynchronous hash provider", async () => {
  const source = Buffer.from("😀abc");
  const input = identity(source);
  const expected = { ...input };
  const pending = verifyText(input, source, {
    ...options, async sha256(copy) { await Promise.resolve(); return digest(copy); },
  });
  input.input_id = "other";
  source.fill(0);
  const checked = await pending;
  assert.equal(checked.text, "😀abc");
  assert.equal(checked.sha256, expected.sha256);
  const length = sourceLengthFor([checked]);
  assert.equal(length(expected), 4);
  for (const wrong of [input, { ...expected, size_bytes: 4 }, { ...expected, sha256: "0".repeat(64) }]) {
    assert.throws(() => length(wrong), failure("source_identity"));
  }
  assert.throws(() => sourceLengthFor([checked, checked]), failure("source_identity"));
  assert.throws(() => toUtf16Ranges({ ...checked }, []), failure("source_identity"));
});

test("reject invalid UTF-8 and lone surrogates even when the replacement bytes match", async () => {
  for (const bad of [[0xc0, 0xaf], [0xed, 0xa0, 0x80], [0xff], [0xf0, 0x9f, 0x98]]) {
    const body = Uint8Array.from(bad);
    await assert.rejects(verifyText(identity(body), body, options), failure("source_encoding"));
  }
  for (const text of ["\ud800", "\udc00", "\ud800a", "a\ude00😀", "\ud800\ud800\udc00"]) {
    await assert.rejects(snapshot(text), failure("source_encoding"));
  }
  assert.equal((await snapshot("😀")).codePoints, 1);
});

test("reject stale or oversized handles without hashing and respect cancellation", async () => {
  const data = bytes("文");
  let calls = 0;
  const config = { ...options, sha256(raw) { calls++; return digest(raw); } };
  const exact = identity(data);
  for (const fields of [
    { size_bytes: 0 }, { size_bytes: 2.5 }, { input_id: "a/b" }, { input_id: "" },
    { input_id: "a".repeat(129) }, { sha256: exact.sha256.toUpperCase() }, { sha256: "0".repeat(63) },
  ]) {
    await assert.rejects(verifyText({ ...exact, ...fields }, data, config), failure("source_identity"));
  }
  await assert.rejects(verifyText(exact, data, { ...config, maxBytes: 2 }), failure("source_limit"));
  await assert.rejects(verifyText(exact, "文", { ...config, signal: AbortSignal.abort() }), { name: "AbortError" });
  assert.equal(calls, 0);
  const controller = new AbortController();
  await assert.rejects(verifyText(exact, data, {
    ...config, signal: controller.signal, sha256(raw) { controller.abort(); return digest(raw); },
  }), { name: "AbortError" });
  await assert.rejects(verifyText(exact, data, { ...config, sha256: () => "0".repeat(64) }), failure("source_identity"));
});

test("preserve original endpoint order and map exclusive ranges and empty insertions", async () => {
  const source = await snapshot("😀e\u0301\r\n![图](a.png)");
  const original = [span(5, 16), span(10, 15), span(0, 1), span(1, 1), span(0, 1), span(16, 16)];
  const mapped = toUtf16Ranges(source, original);
  assert.deepEqual(mapped, [span(6, 17), span(11, 16), span(0, 2), span(2, 2), span(0, 2), span(17, 17)]);
  assert.equal(source.text.slice(mapped[0].start, mapped[0].end), "![图](a.png)");
  assert.deepEqual(original[0], span(5, 16));
  assert.ok(Object.isFrozen(mapped) && mapped.every(Object.isFrozen));
  assert.deepEqual(toUtf16Ranges(await snapshot(""), [span(0, 0)]), [span(0, 0)]);
  for (const bad of [span(-1, 1), span(2, 1), span(0, 17), span(1.5, 2), span(0, Infinity), span(NaN, 1)]) {
    assert.throws(() => toUtf16Ranges(source, [bad]), failure("source_range"));
  }
});

test("scan a full 32 MiB source with sparse, repeated endpoints and an astral last character", async () => {
  const raw = new Uint8Array(options.maxBytes).fill(65);
  raw.set(bytes("😀"), raw.length - 4);
  const input = identity(raw);
  const source = await verifyText(input, raw, options);
  assert.equal(source.codePoints, raw.length - 3);
  const count = source.codePoints;
  const spans = Array.from({ length: 16_384 }, (_, index) => span(index, count));
  const mapped = toUtf16Ranges(source, spans);
  assert.equal(mapped.length, spans.length);
  assert.deepEqual(mapped.at(-1), span(16_383, raw.length - 2));
  assert.deepEqual(toUtf16Ranges(source, [span(count - 1, count)]), [span(raw.length - 4, raw.length - 2)]);
  await assert.rejects(verifyText({ ...input, size_bytes: input.size_bytes + 1 }, raw, options), failure("source_limit"));
});

test("build global segment boundaries from verified originals, including empty and repeated parts", async () => {
  const a = await snapshot("😀\n\nX", "a");
  const b = await snapshot("", "b");
  const c = await snapshot(a.text, "c");
  const joined = await snapshot([a.text, b.text, c.text].join("\n\n"));
  const segments = sourceSegments(joined, [a, b, c]);
  assert.deepEqual(segments, [
    { id: "s1", range: span(0, 4), sha256: a.sha256 },
    { id: "s2", range: span(6, 6), sha256: b.sha256 },
    { id: "s3", range: span(8, 12), sha256: a.sha256 },
  ]);
  assert.ok(Object.isFrozen(segments) && Object.isFrozen(segments[2].range));
  assert.deepEqual(sourceSegments(b), [{ id: "s1", range: span(0, 0), sha256: b.sha256 }]);
  const bad = await snapshot([a.text, b.text, c.text].join("\r\n"));
  assert.throws(() => sourceSegments(bad, [a, b, c]), failure("source_segments"));
  for (const parts of [[], [a, c], [b, a, c], [a, b], Array(257).fill(b)]) {
    assert.throws(() => sourceSegments(joined, parts), failure("source_segments"));
  }
});

function diagnostic(source) {
  return {
    code: "docwen.markdown.cross_reference.non_semantic_target", message: "Invalid reference", severity: "error",
    evidence_schema: "docwen.machine.diagnostic_evidence.v1",
    source: {
      input_id: source.input_id, sha256: source.sha256, encoding: "utf-8",
      coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive",
    },
    range: span(1, 2), related_ranges: [span(2, 4)],
    fixes: [{ fix_id: "docwen.markdown.fix.move_anchor_to_declaration", edits: [
      { range: span(1, 2), replacement: "文" },
      { range: span(4, 4), replacement: "!" },
    ] }],
  };
}

test("project primary, related and fix ranges together without changing the wire values", async () => {
  const source = await snapshot("a😀b😀");
  const item = diagnostic(source);
  const [first, second] = toUtf16Diagnostics(source, [item, { ...item, range: span(3, 4) }]);
  assert.deepEqual(first.range, span(1, 3));
  assert.deepEqual(first.relatedRanges, [span(3, 6)]);
  assert.deepEqual(first.fixes[0].edits, [
    { range: span(1, 3), replacement: "文" }, { range: span(6, 6), replacement: "!" },
  ]);
  assert.deepEqual(second.range, span(4, 6));
  assert.deepEqual(item, diagnostic(source));
  assert.ok(Object.isFrozen(first.fixes[0].edits[0]));
});

test("reject stale evidence, byte-based ranges, overlaps, invalid fix text and empty body spans", async () => {
  const source = await snapshot("a😀b😀");
  for (const change of [
    item => { item.source.input_id = "different"; },
    item => { item.source.sha256 = "0".repeat(64); },
    item => { item.source.coordinate_system = "utf16"; },
    item => { item.source.offset_base = 1; },
    item => { item.artifact_id = "other"; },
    item => { item.range = span(1, 1); },
    item => { item.related_ranges[0] = span(2, 5); },
    item => { item.fixes[0].edits[1].range = span(5, 5); },
    item => { item.fixes[0].edits[1].range = span(1, 3); },
    item => { item.fixes[0].edits.reverse(); },
    item => { item.fixes[0].edits[1].replacement = ""; },
    item => { item.fixes[0].edits[1].replacement = "\udfff"; },
    item => { item.fixes.push(item.fixes[0]); },
  ]) {
    const item = diagnostic(source);
    change(item);
    assert.throws(() => toUtf16Diagnostics(source, [diagnostic(source), item]),
      error => ["source_identity", "source_range", "invalid_diagnostic"].includes(error.code));
  }
});

test("only byte views preserve the verified size and digest", async () => {
  const input = { ...identity(bytes("A")), size_bytes: 2 };
  for (const invalid of [new Uint16Array([65]), new DataView(new ArrayBuffer(2)), new Int8Array([65, 0])]) {
    await assert.rejects(verifyText(input, invalid, options), failure("source_identity"));
  }
});

test("Markdown source diagnostics authorize only their documented severity and fix", async () => {
  const source = await snapshot("a😀b😀");
  const item = diagnostic(source);
  const project = change => toUtf16Diagnostics(source, [{ ...item, ...change }]);
  for (const suffix of ["anchor.dangling", "caption.content_required", "caption.object_mismatch",
    "cross_reference.ambiguous"]) {
    const code = "docwen.markdown." + suffix;
    project({ code, fixes: [] });
    assert.throws(() => project({ code }), { code: "invalid_diagnostic" });
  }
  for (const suffix of ["cross_reference.alias_stale", "image.reference_missing",
    "image.animation_first_frame", "navigation.unresolved", "embed.literal"]) {
    const code = "docwen.markdown." + suffix;
    project({ code, fixes: [], severity: "warning" });
    assert.throws(() => project({ code, fixes: [] }), { code: "invalid_diagnostic" });
    assert.throws(() => project({ code, severity: "warning" }), { code: "invalid_diagnostic" });
  }
  for (const [suffix, fix] of [["anchor.duplicate", "rename_anchor"], ["anchor.invalid_id", "rename_anchor"],
    ["caption.empty_equation_target_required", "add_semantic_id"], ["cross_reference.missing", "add_semantic_id"]]) {
    const code = "docwen.markdown." + suffix;
    project({ code, fixes: [{ ...item.fixes[0], fix_id: "docwen.markdown.fix." + fix }] });
    assert.throws(() => project({ code }), { code: "invalid_diagnostic" });
  }
  assert.throws(() => project({ code: "docwen.markdown.unknown", fixes: [] }), { code: "invalid_diagnostic" });
  assert.throws(() => project({ fixes: [{ ...item.fixes[0], fix_id: "unknown" }] }), { code: "invalid_diagnostic" });
});
