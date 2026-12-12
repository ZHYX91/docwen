import assert from "node:assert/strict";
import test from "node:test";
import {
  containsMachineFrame, decodeFrames, encodeFrame, FrameError,
  MAX_HEADER_BYTES, MAX_MESSAGE_BYTES, parseJsonObject,
} from "@zhyx91/docwen-machine-client";

const bytes = text => new TextEncoder().encode(text);
const text = data => new TextDecoder().decode(data);
const fail = code => error => error instanceof FrameError && error.code === code && error.message === code;

async function* stream(...chunks) {
  yield* chunks;
}

function collect(...chunks) {
  return Array.fromAsync(decodeFrames(stream(...chunks)));
}

test("encode UTF-8 bytes with one canonical header and preserve scalar values", async () => {
  const value = { id: "1", params: { text: "😀\r\n文e\u0301", bool: false, data: [1.25, true, null] } };
  const json = JSON.stringify(value);
  const frame = encodeFrame(value);
  assert.equal(text(frame), "Content-Length: " + bytes(json).length + "\r\n\r\n" + json);
  const split = Array.from(frame, b => Uint8Array.of(b));
  const [result] = await collect(...split);
  assert.deepEqual(result, value);
  assert.throws(() => { result.params.data[0] = 7; }, TypeError);
  assert.ok(Object.isFrozen(result) && Object.isFrozen(result.params));
});

test("accept clean EOF and multiple frames across every byte boundary", async () => {
  const frames = Buffer.concat([encodeFrame({ a: "一" }), encodeFrame({ id: 7 })]);
  assert.deepEqual(await collect(), []);
  for (let i = 0; i <= frames.length; i++) {
    assert.deepEqual(await collect(frames.subarray(0, i), new Uint8Array(), frames.subarray(i)), [{ a: "一" }, { id: 7 }]);
  }
});

test("advance only on demand and propagate source errors unchanged", async () => {
  let pulls = 0;
  const problem = new Error("broken pipe");
  async function* source() {
    pulls++;
    yield Buffer.concat([encodeFrame({ n: 1 }), encodeFrame({ n: 2 })]);
    pulls++;
    throw problem;
  }
  const messages = decodeFrames(source());
  assert.equal(pulls, 0);
  assert.equal((await messages.next()).value.n, 1);
  assert.equal((await messages.next()).value.n, 2);
  assert.equal(pulls, 1);
  await assert.rejects(messages.next(), error => error === problem);
});

test("reject noncanonical length and framing before allocating a body", async () => {
  for (const length of ["0", "02", "-1", "+1", " 2", "2 ", "2.0", "2e0", "\u00A02"]) {
    await assert.rejects(collect(bytes("Content-Length: " + length + "\r\n\r\n{}")), fail("invalid_frame_header"));
  }
  for (const header of ["Content-Length: 2\n\n", "Content-length: 2\r\n\r\n",
    "Content-Length: 2\r\nContent-Length: 2\r\n\r\n", "Content-Length: 2\r\nX: y\r\n\r\n"]) {
    await assert.rejects(collect(bytes(header)), fail("invalid_frame_header"));
  }
  await assert.rejects(collect(bytes("x".repeat(MAX_HEADER_BYTES + 1))), fail("frame_header_too_large"));
  await assert.rejects(collect(bytes("Content-Length: 16777217\r\n\r\n")), fail("frame_too_large"));
});

test("a valid prefix never hides a truncated or malformed tail", async () => {
  const prefix = encodeFrame({ done: true });
  await assert.rejects(collect(prefix, bytes("Content-Length: 1\r\n")), fail("frame_header_truncated"));
  await assert.rejects(collect(prefix, bytes("Content-Length: 5\r\n\r\n{}")), fail("frame_length_mismatch"));
  await assert.rejects(collect(prefix, bytes("Content-Length: 1\r\n\r\n{")), fail("invalid_frame_payload"));
  await assert.rejects(collect(prefix, bytes("Content-Length: 2\r\n\r\n{}!")), fail("frame_header_truncated"));
});

test("accept exactly 16 MiB and reject one extra encoded byte", async () => {
  const overhead = bytes('{"x":""}').length;
  const x = "a".repeat(MAX_MESSAGE_BYTES - overhead - 4) + "😀";
  const frame = encodeFrame({ x });
  assert.equal(frame.length, MAX_MESSAGE_BYTES + bytes("Content-Length: 16777216\r\n\r\n").length);
  const [decoded] = await collect(frame);
  assert.equal(decoded.x, x);
  assert.throws(() => encodeFrame({ x: x + "!" }), fail("frame_too_large"));
});

test("reject invalid UTF-8, BOMs, bad JSON, nonobjects and unpaired surrogates", () => {
  assert.throws(() => parseJsonObject(Uint8Array.of(0xff)), fail("invalid_unicode"));
  for (const input of ["", "\ufeff{}", "null", "[]", "{}\u00a0", " \ntrue", "1", '"hi"', '{"a":NaN}', '{"a":01}',
    '{"x":true,}', '{"x":[1,]}', '{x:1}', '{"x":', '{"x":-}', '{"x":2e}', '{"x":"\\x"}', '{"x":"\t"}',
    '{"x":1}{}', '{"x":}']) {
    assert.throws(() => parseJsonObject(bytes(input)), fail("invalid_frame_payload"));
  }
  for (const input of ['{"x":"\\ud800"}', '{"\\udFFF":1}']) {
    assert.throws(() => parseJsonObject(bytes(input)), fail("invalid_unicode"));
  }
  assert.deepEqual(parseJsonObject(bytes(' \r\n{\t"x":"\\ud83d\\ude00"}\n')), { x: "😀" });
});

test("compare decoded property names at each nesting level without leaking input", () => {
  for (const input of ['{"secret":0,"secret":1}', '{"x":[{"x":1,"\\u0078":0}]}',
    '{"😀":1,"\\ud83d\\ude00":2}', '{"__proto__":1,"__proto__":2}']) {
    assert.throws(() => parseJsonObject(bytes(input)), fail("duplicate_key"));
  }
  const result = parseJsonObject(bytes('{"__proto__":{"x":true},"k":[{"k":1},{"k":null}]}'));
  assert.equal(Object.getPrototypeOf(result), Object.prototype);
  assert.equal(result.x, undefined);
  assert.equal(Object.hasOwn(result, "__proto__"), true);
  assert.deepEqual(JSON.parse(text(encodeFrame(result)).split("\r\n\r\n")[1]), result);
});

test("integer precision is a client constraint and rounded identities are refused", () => {
  for (const token of ["9007199254740992", "-9007199254740993", "1e999", "1e-900", "1.0000000000000001",
    "9.0071992547409911e15", "1e16", "0.999999999999999999"]) {
    assert.throws(() => parseJsonObject(bytes('{"id":' + token + '}')), fail("number_out_of_range"));
  }
  const values = parseJsonObject(bytes('{"a":[1.0,10e-1,5.25,9007199254740991,-9007199254740991,0e-999]}'));
  assert.deepEqual(values.a, [1, 1, 5.25, Number.MAX_SAFE_INTEGER, Number.MIN_SAFE_INTEGER, 0]);
});

test("do not silently replace unsupported values or invoke getters or custom serializers", () => {
  let calls = 0;
  const circular = {};
  circular.loop = circular;
  for (const value of [undefined, null, 42, [], { x: undefined }, { x: [1, , 2] }, { x: 1n },
    { get x() { calls++; return 1; } }, { toJSON() { calls++; return {}; } },
    { x: new Date() }, { [Symbol()]: true }, circular]) {
    assert.throws(() => encodeFrame(value), fail("invalid_frame_payload"));
  }
  assert.equal(calls, 0);
  for (const value of [NaN, Infinity, -Infinity, 2 ** 54]) {
    assert.throws(() => encodeFrame({ x: value }), fail("number_out_of_range"));
  }
  assert.throws(() => encodeFrame({ x: "\ud800" }), fail("invalid_unicode"));
  assert.throws(() => encodeFrame({ ["\udfff"]: 1 }), fail("invalid_unicode"));
});

test("bound nesting before stack exhaustion in either direction", () => {
  const nested = n => '{"x":' + "[".repeat(n) + "0" + "]".repeat(n) + '}';
  encodeFrame(parseJsonObject(bytes(nested(127))));
  assert.throws(() => encodeFrame(JSON.parse(nested(128))), fail("depth_limit"));
  assert.throws(() => parseJsonObject(bytes(nested(128))), fail("depth_limit"));
});

test("stderr inspection keeps byte offsets and rejects false positives", () => {
  const log = bytes("普通日志 😀\nContent-Length: 9999\r\n\r\nx\n");
  const frame = encodeFrame({ jsonrpc: "2.0", id: "1", result: {} });
  assert.equal(containsMachineFrame(Buffer.concat([log, frame, log])), true);
  assert.equal(containsMachineFrame(Buffer.concat([log, frame.subarray(0, -1)])), false);
  assert.equal(containsMachineFrame(encodeFrame({ message: "not RPC" })), false);
  assert.equal(containsMachineFrame(bytes("Content-Length: 7\r\n\r\ninvalid")), false);
});
