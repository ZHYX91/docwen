import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { readFileSync } from "node:fs";
import { PassThrough } from "node:stream";
import test from "node:test";
import { encodeFrame } from "../dist/frames.js";
import { withMachine } from "../dist/session.js";

const hello = JSON.parse(readFileSync(new URL("../../../contracts/fixtures/valid/machine.initialize.response.json", import.meta.url)));
const response = encodeFrame({ ...hello, id: "1" });
const never = () => new Promise(() => {});
const ok = { code: 0, signal: null };
const tick = () => new Promise(resolve => setImmediate(resolve));
function setup() {
  const exit = Promise.withResolvers(), controller = new AbortController();
  const stdout = new PassThrough(), stderr = new PassThrough();
  const calls = [];
  const owner = {
    ready: Promise.resolve(), stdout, stderr, exit: exit.promise,
    async write() { calls.push("write"); stdout.write(response); },
    async endInput() { calls.push("end"); stdout.end(); stderr.end(); exit.resolve(ok); },
    async terminate() { calls.push("kill"); stdout.end(); stderr.end(); exit.resolve({ code: null, signal: "SIGTERM" }); },
    async confirmStopped() { calls.push("confirmed"); return true; },
  };
  const options = {
    view: "2.0", client: { name: "fixture", version: "1" }, signal: controller.signal,
    deadline: performance.now() + 1000, now: () => performance.now(), queryTimeoutMs: 200,
    closeTimeoutMs: 60, terminateTimeoutMs: 80, cancelGraceMs: 30, stderrBytes: 65536,
    limits: { artifacts: 2, entries: 2, relations: 2, totalBytes: 16, artifactBytes: 16 },
    start() { calls.push("start"); return owner; }, acceptsVersion: () => true, async recheck() {},
  };
  return { owner, options, calls, stdout, stderr, controller, exit };
}

test("cancel before start or expiration never acquires an owner", async () => {
  const p = setup();
  p.controller.abort();
  await assert.rejects(withMachine(p.options, never), { category: "cancelled" });
  p.options.signal = new AbortController().signal;
  p.options.deadline = p.options.now() - 1;
  await assert.rejects(withMachine(p.options, never), { category: "timeout" });
  assert.deepEqual(p.calls, []);
});

test("ready gates the first write, with early pipe and exit observers", async () => {
  const p = setup();
  const ready = Promise.withResolvers();
  p.owner.ready = ready.promise;
  const run = withMachine(p.options, async () => 17);
  await tick();
  assert.deepEqual(p.calls, ["start"]);
  ready.resolve();
  assert.equal(await run, 17);
  assert.deepEqual(p.calls, ["start", "write", "end", "confirmed"]);
});

for (const mode of ["early-data", "early-exit", "stderr-frame", "stderr-limit", "bad-exit", "signalled",
  "stdin-failed", "hung-input", "hung-confirm", "no-eof", "no-stderr-end", "unowned"]) {
  test("a clean result requires every close condition: " + mode, async () => {
    const p = setup();
    const { owner, stdout, stderr, exit, calls } = p;
    if (mode === "early-data" || mode === "early-exit") {
      owner.ready = never();
      if (mode === "early-data") stdout.write(response.subarray(0, 2));
      else exit.resolve(ok);
    }
    if (mode === "stderr-frame") {
      stderr.write("debug ");
      stderr.write(response.subarray(0, 10));
      stderr.write(response.subarray(10));
      stderr.write(" trailer");
    }
    if (mode === "stderr-limit") stderr.write(Buffer.alloc(65537));
    if (mode === "bad-exit" || mode === "signalled") owner.endInput = async () => {
      exit.resolve(mode === "bad-exit" ? { code: 9, signal: null } : { code: 0, signal: "SIGINT" });
      stdout.end();
      stderr.end();
    };
    if (mode === "stdin-failed") owner.write = async () => {
      stdout.write(response);
      await tick();
      throw Object.assign(Error("sensitive path"), { code: "EPIPE" });
    };
    if (mode === "hung-input") owner.endInput = never;
    if (mode === "hung-confirm") owner.confirmStopped = never;
    if (mode === "no-eof" || mode === "no-stderr-end") owner.endInput = async () => {
      exit.resolve(ok);
      if (mode === "no-eof") stderr.end();
      else stdout.end();
    };
    if (mode === "unowned") owner.confirmStopped = async () => false;
    await assert.rejects(withMachine(p.options, async () => 42), error => {
      assert.equal(error.name, "MachineError");
      assert.doesNotMatch(error.message, /sensitive/);
      if (mode === "stderr-frame") assert.equal(error.code, "stderr_frame");
      if (mode === "no-eof" || mode === "no-stderr-end" || mode.startsWith("hung")) {
        assert.equal(error.code, "close_timeout");
        assert.ok(calls.includes("kill"));
      }
      if (mode === "unowned" || mode === "hung-confirm") assert.equal(error.close.stopped, false);
      return true;
    });
  });
}

test("backpressure prevents reuse while write is pending", async () => {
  const p = setup();
  const release = Promise.withResolvers();
  p.owner.write = async () => { p.stdout.write(response); await release.promise; };
  let called = false;
  const result = withMachine(p.options, async () => { called = true; });
  await tick();
  assert.equal(called, false);
  release.resolve();
  await result;
  assert.equal(called, true);
});

test("absolute time budget does not reset between queries or while the callback is hung", async () => {
  const p = setup();
  let now = 0;
  p.options.now = () => now;
  p.options.deadline = 400;
  await assert.rejects(withMachine(p.options, async s => {
    now = 401;
    return s.query("capability/list", {});
  }), { category: "timeout" });
  assert.equal(p.calls.filter(call => call === "write").length, 1);
  const hung = setup();
  hung.options.deadline = performance.now() + 50;
  await assert.rejects(withMachine(hung.options, never), error => error.category === "timeout" && error.close.callbacksPending);
});

test("no response and failed startup remain distinct", async () => {
  const p = setup();
  p.options.queryTimeoutMs = 25;
  p.owner.write = async () => {};
  await assert.rejects(withMachine(p.options, never), { category: "timeout", phase: "initialize" });
  p.options.start = () => { throw Object.assign(Error("permission"), { code: "EACCES" }); };
  await assert.rejects(withMachine(p.options, never), { category: "permission" });
});

for (const mode of ["ok", "truncated", "nonzero", "hang"]) {
  test("actual stdio child drains or terminates: " + mode, async t => {
    const p = setup();
    p.options.deadline = performance.now() + 7000;
    p.options.queryTimeoutMs = 4000;
    p.options.closeTimeoutMs = mode === "hang" ? 100 : 2000;
    p.options.terminateTimeoutMs = 2000;
    const script = `
      process.stdin.once("data", () => process.stdout.write(Buffer.from(process.argv[1], "base64")));
      process.stdin.once("end", () => {
        if (process.argv[2] === "truncated") process.stdout.write("Content-Length: 7\\r\\n\\r\\n{");
        if (process.argv[2] === "nonzero") process.exitCode = 1;
        if (process.argv[2] === "hang") setInterval(() => {}, 1000);
      });
    `;
    const child = spawn(process.execPath, ["-e", script, Buffer.from(response).toString("base64"), mode],
      { windowsHide: true, stdio: "pipe" });
    const exit = new Promise(resolve => child.once("exit", (code, signal) => resolve({ code, signal })));
    const closed = new Promise(resolve => child.once("close", () => resolve(true)));
    t.after(async () => { if (child.exitCode === null && child.signalCode === null) child.kill(); await closed; });
    child.stdin.on("error", () => {});
    p.options.start = () => ({
      stdout: child.stdout, stderr: child.stderr, exit,
      ready: new Promise((resolve, reject) => { child.once("spawn", resolve); child.once("error", reject); }),
      write: frame => new Promise((resolve, reject) => child.stdin.write(frame, error => error ? reject(error) : resolve())),
      endInput: async () => { child.stdin.end(); },
      terminate: async () => { child.kill(); },
      confirmStopped: () => closed,
    });
    const result = withMachine(p.options, async () => 42);
    if (mode === "ok") assert.equal(await result, 42);
    else await assert.rejects(result, error => {
      assert.ok(error.close.stopped);
      assert.equal(error.code, { truncated: "frame_length_mismatch", nonzero: "abnormal_exit", hang: "close_timeout" }[mode]);
      return true;
    });
  });
}

test("stderr rejects complete RPC messages even when the ID exceeds JS integer precision", async () => {
  const { owner, options, stderr } = setup();
  const end = owner.endInput;
  owner.endInput = async () => {
    const body = '{"jsonrpc":"2.0","id":9007199254740992,"error":{"code":-32602,"message":"Invalid params"}}';
    stderr.write("log Content-Length: " + Buffer.byteLength(body) + "\r\n\r\n" + body);
    await end();
  };
  await assert.rejects(withMachine(options, async () => 42), { code: "stderr_frame" });
});
