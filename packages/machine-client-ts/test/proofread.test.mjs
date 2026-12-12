import { readFileSync } from "node:fs";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import test from "node:test";
import { runInNewContext } from "node:vm";
import {
  parseProofreadReport, ProofreadError, PROOFREAD_REPORT_LIMIT_BYTES, verifyProofreadSource,
} from "../dist/proofread.js";
import { sourceLengthFor, TextError, verifyText } from "../dist/text.js";

const sha256 = bytes => createHash("sha256").update(bytes).digest("hex");
const options = { sha256, maxBytes: 32 * 1024 * 1024 };
const input = bytes => ({ input_id: "note", size_bytes: bytes.byteLength, sha256: sha256(bytes) });
const snapshot = text => verifyText(input(Buffer.from(text)), text, options);
const json = report => Buffer.from(JSON.stringify(report));
const rejected = (code = "invalid_proofread_report") => error =>
  error instanceof ProofreadError && error.code === code && error.message === code;
const identityError = error => error instanceof TextError && error.code === "source_identity";
const point = (offset, line, column) => ({ offset, line, column });
const issue = (source, rule_key, start, end, text) => ({
  source, rule_key, range: { start, end }, matched_text: text, error_text: text,
  suggestion: "human advice", error_type: "",
});
const fix = { kind: "replace_text", replacement: "", applicable: true };
function report(source, ...issues) {
  const summary = {};
  for (const item of issues) summary[item.rule_key] = (summary[item.rule_key] ?? 0) + 1;
  return {
    schema: "docwen.proofread_report.v2", file: "note.md",
    source: { content_sha256: source.sha256, encoding: "utf-8", decode_errors: "replace" },
    location_contract: {
      id: "docwen.proofread-text-range", version: 1, coordinate_system: "unicode_code_point",
      offset_base: 0, line_base: 0, column_base: 0, range_end: "exclusive",
    },
    checks_enabled: { symbol_pairing: true, symbol_correction: true, typos_rule: true, sensitive_word: true },
    issues, summary,
  };
}

const text = "\ufeff😀e\u0301\r\n错\r１\n(";
function sample(source) {
  return report(source,
    issue("pairing", "symbol_pair", point(10, 3, 0), point(11, 3, 1), "("),
    { ...issue("typo", "typo", point(6, 1, 0), point(7, 1, 1), "错"), fix: { ...fix } },
    issue("sensitive", "sensitive", point(1, 0, 1), point(6, 1, 0), "😀e\u0301\r\n"),
    { ...issue("symbol", "symbol_correct", point(8, 2, 0), point(9, 2, 1), "１"),
      fix: { ...fix, replacement: "1" } },
    issue("typo", "typo", point(3, 0, 3), point(5, 0, 5), "\u0301\r"),
  );
}

test("preserve all four rules, overlapping findings, CRLF midpoint, EOF and explicit fixes only", async () => {
  const source = await snapshot(text);
  const value = sample(source);
  const parsed = parseProofreadReport(json(value), source, { typos_rule: true, symbol_correction: true });
  assert.deepEqual(parsed, value);
  assert.equal(parsed.issues[1].fix.replacement, "");
  assert.equal(parsed.issues[4].fix, undefined);
  for (const item of [parsed, parsed.source, parsed.summary, parsed.issues, parsed.issues[0].range.start,
    parsed.issues[1].fix]) assert.ok(Object.isFrozen(item));
  const bytes = Buffer.from(text);
  const other = await verifyProofreadSource(input(bytes), bytes, options);
  assert.deepEqual(parseProofreadReport(json(value), other), value);
});

test("allow an empty report with no active checks and reject expected option drift", async () => {
  const source = await snapshot("");
  const value = report(source);
  for (const key of Object.keys(value.checks_enabled)) value.checks_enabled[key] = false;
  const bytes = json(value);
  assert.deepEqual(parseProofreadReport(bytes, source, value.checks_enabled), value);
  for (const expected of [{ typos_rule: true }, { enable_typos_rule: false }, { symbol_pairing: 0 }, []]) {
    assert.throws(() => parseProofreadReport(bytes, source, expected), rejected());
  }
  value.summary.typo = 0;
  assert.throws(() => parseProofreadReport(json(value), source), rejected());
});

test("bind replacement decoding to raw bytes and restrict it to the report source", async () => {
  const bytes = Buffer.from([0x61, 0xff, 0xe2, 0x82]);
  const source = await verifyProofreadSource(input(bytes), bytes, options);
  assert.equal(source.text, "a��");
  assert.equal(source.sha256, sha256(bytes));
  assert.ok(Object.isFrozen(source));
  const value = report(source, issue("typo", "typo", point(1, 0, 1), point(3, 0, 3), "��"));
  assert.deepEqual(parseProofreadReport(json(value), source), value);
  await assert.rejects(verifyText(input(bytes), bytes, options), { code: "source_encoding" });
  assert.throws(() => sourceLengthFor([source]), identityError);
  const strict = await snapshot(source.text);
  assert.throws(() => parseProofreadReport(json(value), strict), rejected("proofread_source_mismatch"));
  for (const forged of [{ ...source }, { ...strict }, Object.create(source), new Proxy(strict, {}), null]) {
    assert.throws(() => parseProofreadReport(json(value), forged), identityError);
  }
});

test("verify a private copy, reject identity or limit failures, respect cancellation", async () => {
  const view = Buffer.from("#" + text + "!").subarray(1, -1);
  const handle = input(view);
  const pending = verifyProofreadSource(handle, view, {
    ...options, async sha256(copy) { await Promise.resolve(); return sha256(copy); },
  });
  view.fill(0);
  handle.input_id = "rewritten";
  const source = await pending;
  assert.equal(source.text, text);
  assert.equal(source.input_id, "note");
  const raw = Buffer.from(text);
  for (const change of [{ input_id: "" }, { size_bytes: 1 }, { sha256: "0".repeat(64) }, { sha256: "bad" }]) {
    await assert.rejects(verifyProofreadSource({ ...input(raw), ...change }, raw, options), identityError);
  }
  await assert.rejects(verifyProofreadSource(input(raw), raw, { ...options, maxBytes: raw.length - 1 }),
    { code: "source_limit" });
  const controller = new AbortController();
  await assert.rejects(verifyProofreadSource(input(raw), raw, {
    ...options, signal: controller.signal, sha256(bytes) { controller.abort(); return sha256(bytes); },
  }), { name: "AbortError" });
});

test("close every object and enforce all required fields", async () => {
  const source = await snapshot(text);
  for (const select of [
    r => r, r => r.source, r => r.location_contract, r => r.checks_enabled, r => r.issues[1],
    r => r.issues[1].range, r => r.issues[1].range.start, r => r.issues[1].range.end, r => r.issues[1].fix,
  ]) {
    const extra = sample(source);
    select(extra).extra = null;
    assert.throws(() => parseProofreadReport(json(extra), source), rejected());
    for (const name of Object.keys(select(sample(source)))) {
      if (name === "fix") continue;
      const missing = sample(source);
      delete select(missing)[name];
      assert.throws(() => parseProofreadReport(json(missing), source), rejected(), name);
    }
  }
});

test("validate contract constants, rule pairs, enabled checks, summary, and fix authorization", async () => {
  const source = await snapshot(text);
  for (const mutate of [
    r => r.schema = "docwen.proofread_report.v1", r => r.file = "", r => r.file = 1,
    r => r.source.encoding = "utf-16", r => r.source.decode_errors = "strict",
    r => r.source.content_sha256 = source.sha256.toUpperCase(), r => r.checks_enabled.typos_rule = 1,
    ...Object.keys(sample(source).location_contract).map(key => r => r.location_contract[key] = null),
    ...Object.keys(sample(source).checks_enabled).map(key => r => r.checks_enabled[key] = false),
    r => r.summary = [], r => r.summary.typo = 1, r => delete r.summary.symbol_pair,
    r => r.summary.constructor = 1, r => r.summary.typo = "2", r => r.issues = {},
    r => r.issues[1].source = "constructor", r => r.issues[1].source = "symbol",
    r => r.issues[1].rule_key = "symbol_correct", r => r.issues[1].suggestion = null,
    r => r.issues[1].error_type = [], r => r.issues[1].error_text = "other",
    r => r.issues[0].fix = fix, r => r.issues[2].fix = fix, r => r.issues[1].fix.kind = "delete",
    r => r.issues[1].fix.replacement = 42, r => r.issues[1].fix.applicable = false,
  ]) {
    const bad = sample(source);
    mutate(bad);
    assert.throws(() => parseProofreadReport(json(bad), source), rejected(), String(mutate));
  }
});

test("reconcile every endpoint and string with raw decoded source, never normalize or search", async () => {
  const source = await snapshot(text);
  for (const mutate of [
    r => r.issues[0].range.end.offset++, r => r.issues[1].range.end.offset--,
    r => r.issues[1].range.end.column = -1, r => r.issues[1].range.start.offset = 6.5,
    r => r.issues[2].range.start.column++, r => r.issues[2].range.end.line = 0,
    r => r.issues[4].range.end = point(5, 1, 0),
    r => r.issues[2].error_text = r.issues[2].matched_text = "😀é\r\n",
    r => r.issues[1].error_text = r.issues[1].matched_text = "１",
    r => r.issues[1].error_text = r.issues[1].matched_text = "",
  ]) {
    const bad = sample(source);
    mutate(bad);
    assert.throws(() => parseProofreadReport(json(bad), source), rejected(), String(mutate));
  }
});

test("strict UTF-8 JSON, duplicate keys and invalid numbers never expose private content", async () => {
  const source = await snapshot(text);
  const raw = JSON.stringify(sample(source));
  for (const bad of [
    raw.replace('"offset":10', '"offset":10,"\\u006fffset":10'),
    raw.replace('"offset":10', '"offset":10.0000000000000001'),
    raw.replace('"offset":10', '"offset":9007199254740992'),
    raw.replace('"note.md"', '"private\\ud800"'), "\ufeff" + raw, raw + "private", "[]",
    Buffer.concat([Buffer.from(raw.split("note.md")[0]), Buffer.from([0xff]), Buffer.from(raw.split("note.md")[1])]),
  ]) assert.throws(() => parseProofreadReport(Buffer.from(bad), source), rejected());
});

test("accept byte views across window boundaries, reject non-byte views and lookalikes", async () => {
  const foreign = runInNewContext("Uint8Array");
  const raw = new foreign(Buffer.from(text));
  const source = await verifyProofreadSource(input(raw), raw, options);
  const value = sample(source);
  assert.deepEqual(parseProofreadReport(new foreign(json(value)), source), value);
  for (const wrong of [new Uint16Array(), new DataView(new ArrayBuffer(0)), { [Symbol.toStringTag]: "Uint8Array" }]) {
    await assert.rejects(verifyProofreadSource(input(Buffer.alloc(0)), wrong, options), identityError);
    assert.throws(() => parseProofreadReport(wrong, source), rejected());
  }
});

test("enforce the inclusive 16 MiB report byte limit", async () => {
  const source = await snapshot("");
  const value = report(source);
  const bytes = Buffer.alloc(PROOFREAD_REPORT_LIMIT_BYTES + 1, 0x20);
  json(value).copy(bytes);
  assert.equal(PROOFREAD_REPORT_LIMIT_BYTES, 16 * 1024 * 1024);
  assert.deepEqual(parseProofreadReport(bytes.subarray(0, -1), source), value);
  assert.throws(() => parseProofreadReport(bytes, source), rejected("proofread_report_limit"));
});

test("published empty report and retired version key follow the same runtime contract", async () => {
  const read = path => readFileSync(new URL("../../../contracts/fixtures/" + path, import.meta.url));
  const source = await snapshot("");
  assert.deepEqual(parseProofreadReport(read("valid/proofread-report.empty.json"), source).issues, []);
  assert.throws(() => parseProofreadReport(read("invalid/proofread-report.old-version-field.json"), source), rejected());
});
