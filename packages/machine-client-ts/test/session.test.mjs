import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { PassThrough } from "node:stream";
import test from "node:test";
import { encodeFrame } from "../dist/frames.js";
import {
  buildMarkdownBindings, MachineError, MarkdownError, parseMarkdownAnalysis, ProofreadError,
  TextError, verifyText, withMachine,
} from "../dist/index.js";

function fixture(name) {
  return JSON.parse(readFileSync(new URL("../../../contracts/fixtures/valid/machine." + name + ".json", import.meta.url)));
}
const hello = fixture("initialize.response").result;
const catalog = fixture("capability-list.response").result;
const [request, planned, , accepted, progress, completed] = fixture("task-lifecycle.trace");
const reply = (id, result) => ({ jsonrpc: "2.0", id, result });
const notification = (method, data) => ({ jsonrpc: "2.0", method,
  params: { task_id: accepted.result.task_id, sequence: 2, diagnostics: [], ...data } });
const cancelled = notification("task/cancelled", { reason: "Cancelled" });
const failed = notification("task/failed", { error: fixture("task-failed.trace")[2].params.error });

function peer() {
  const stdout = new PassThrough(), stderr = new PassThrough();
  const exit = Promise.withResolvers();
  const controller = new AbortController();
  const writes = [], events = [];
  const send = (...messages) => stdout.write(Buffer.concat(messages.map(encodeFrame)));
  const owner = {
    stdout, stderr, exit: exit.promise, ready: Promise.resolve(),
    async write(frame) {
      const message = JSON.parse(Buffer.from(frame).toString().split("\r\n\r\n")[1]);
      writes.push(message);
      const { id, method } = message;
      if (state.respond?.(message)) return;
      if (method === "initialize") send(reply(id, hello));
      else if (method === "capability/list") send(reply(id, catalog));
      else if (method === "task/plan") send(reply(id, planned.result));
      else if (method === "task/execute") send(reply(id, accepted.result), progress, completed);
      else if (method === "task/cancel") send(reply(id, { ...message.params, state: "cancellation_requested" }), cancelled);
      else throw Error("unexpected method " + method);
    },
    async endInput() {
      events.push("end");
      state.tail?.();
      stdout.end();
      stderr.end();
      exit.resolve({ code: 0, signal: null });
    },
    async terminate() { events.push("terminate"); },
    async confirmStopped() { events.push("confirm"); return true; },
  };
  const stage = {
    root: request.params.output.staging_root.path,
    async checkEmpty() { events.push("empty"); },
    async capture(locator) {
      const artifact = completed.params.bundle.artifacts.find(row => row.locator === locator);
      events.push("capture");
      return { identity: locator, bytes: artifact.size_bytes, sha256: artifact.sha256, handle: {} };
    },
  };
  const options = {
    signal: controller.signal, view: "2.0", client: { name: "Test", version: "1.0.0" },
    now: () => performance.now(), deadline: performance.now() + 3000, queryTimeoutMs: 1000,
    cancelGraceMs: 100, closeTimeoutMs: 150, terminateTimeoutMs: 150, stderrBytes: 65536,
    limits: { artifacts: 1024, entries: 1024, relations: 4096, artifactBytes: 100000, totalBytes: 100000 },
    start() { events.push("start"); return owner; },
    acceptsVersion: version => version === hello.server.version,
    async recheck(input) { assert.ok(Object.isFrozen(input.inputs[0])); events.push("recheck"); },
  };
  const state = { send, owner, writes, events, stage, options, controller };
  return state;
}
async function plan(session, stage) {
  const { capabilities } = await session.query("capability/list", {});
  const { inputs, options } = request.params;
  return session.plan({ capability: capabilities[0], inputs, options }, stage);
}
function execute(p, sink) {
  return withMachine(p.options, async s => s.execute(await plan(s, p.stage), "authorized", sink));
}

test("same-chunk acceptance, progress and completion allow another call before clean close", async () => {
  const p = peer();
  let escaped;
  const value = await withMachine(p.options, async session => {
    escaped = session;
    const first = await plan(session, p.stage);
    assert.ok(Object.isFrozen(first.effective_options));
    const result = await session.execute(first, "confirmed", event => p.events.push(event.completed));
    assert.equal(result.captures.size, completed.params.bundle.artifacts.length);
    assert.deepEqual(p.events.slice(0, 5), ["start", "empty", "recheck", "empty", 50]);
    assert.ok(!p.events.includes("end"));
    return session.query("capability/list", {});
  });
  assert.equal(value.capabilities[0].capability_id, request.params.capability_id);
  assert.deepEqual(p.events.slice(-2), ["end", "confirm"]);
  assert.equal(new Set(p.writes.map(m => m.id)).size, p.writes.length);
  assert.ok(p.writes.every(m => typeof m.id === "string"));
  await assert.rejects(escaped.query("capability/list", {}), { code: "session_closed" });
});

test("a queued execute cannot enter recheck after the work boundary", async () => {
  const p = peer();
  const release = Promise.withResolvers();
  p.options.recheck = async () => {
    p.events.push("recheck");
    await release.promise;
  };
  let late;
  try {
    const value = await withMachine(p.options, async session => {
      const item = await plan(session, p.stage);
      late = Promise.resolve().then(() => {}).then(() => {}).then(() => {})
        .then(() => session.execute(item, "authorized")).catch(error => error);
      return 42;
    });
    assert.equal(value, 42);
    assert.deepEqual(p.events, ["start", "empty", "end", "confirm"]);
  } finally {
    release.resolve();
  }
  assert.equal((await late).code, "session_closed");
  assert.ok(!p.writes.some(message => message.method === "task/execute"));
});

test("returning from work with a pending recheck aborts the callback and reports it", async () => {
  const p = peer();
  const release = Promise.withResolvers();
  let pending;
  p.options.recheck = async (_, signal) => {
    pending = signal;
    await release.promise;
  };
  try {
    await assert.rejects(withMachine(p.options, async session => {
      void session.execute(await plan(session, p.stage), "authorized");
      return 42;
    }), error => error.code === "unfinished_operation" && error.close.callbacksPending && error.close.stopped);
    assert.equal(pending.aborted, true);
    assert.deepEqual(p.events.slice(-2), ["end", "confirm"]);
  } finally {
    release.resolve();
  }
});

test("busy is immediate and never queues an extra call", async () => {
  const p = peer();
  await withMachine(p.options, async s => {
    const one = s.query("capability/list", {});
    await assert.rejects(s.query("capability/list", {}), { code: "session_busy" });
    await one;
  });
  assert.equal(p.writes.length, 2);
});

for (const behavior of ["forged", "replay", "other-session", "confirmation", "root-drift", "unawaited", "forged-capability"]) {
  test("reject " + behavior + " without another execution", async () => {
    const p = peer();
    let foreign;
    if (behavior === "other-session") {
      const other = peer();
      foreign = await withMachine(other.options, s => plan(s, other.stage));
    }
    if (behavior === "confirmation") p.respond = ({ method, id }) => {
      if (method !== "task/plan") return false;
      p.send(reply(id, { ...planned.result, requires_confirmation: true }));
      return true;
    };
    await assert.rejects(withMachine(p.options, async session => {
      if (behavior === "forged-capability") {
        return session.plan({ capability: catalog.capabilities[0], options: {}, inputs: request.params.inputs }, p.stage);
      }
      const original = await plan(session, p.stage);
      if (behavior === "replay") await session.execute(original, "authorized");
      if (behavior === "root-drift") p.stage.root += "changed";
      if (behavior === "unawaited") { void session.query("capability/list", {}); return; }
      return session.execute(foreign ?? (behavior === "forged" ? { ...original } : original), "authorized");
    }), MachineError);
    assert.equal(p.writes.filter(m => m.method === "task/execute").length, behavior === "replay" ? 1 : 0);
  });
}

for (const mode of ["before-acceptance", "ack-first", "terminal-first", "raced-completion", "wrong-bundle", "missing-ack", "wrong-id", "no-acceptance"]) {
  test("cancellation " + mode, async () => {
    const p = peer();
    p.options.cancelGraceMs = 35;
    p.respond = ({ method, id, params }) => {
      if (method === "task/execute") {
        if (mode === "no-acceptance") { p.controller.abort(); return true; }
        if (mode === "before-acceptance") p.controller.abort();
        p.send(reply(id, accepted.result), progress);
        return true;
      }
      if (method !== "task/cancel") return false;
      const ack = reply(id, { task_id: mode === "wrong-id" ? "another" : params.task_id, state: "cancellation_requested" });
      if (mode === "missing-ack") p.send(cancelled);
      else if (mode === "terminal-first") p.send(cancelled, ack);
      else if (mode === "wrong-bundle") {
        const late = structuredClone(completed);
        late.params.bundle.task_id = "other.task";
        p.send(ack, late);
      }
      else p.send(ack, mode === "raced-completion" ? completed : cancelled);
      return true;
    };
    await assert.rejects(execute(p, () => p.controller.abort()), error => {
      assert.equal(error.category, "cancelled");
      assert.equal(error.cancellationRequested, true);
      assert.equal(error.terminal, mode === "raced-completion" ? "completed" :
        mode === "no-acceptance" || mode === "wrong-id" || mode === "wrong-bundle" ? "unconfirmed" : "cancelled");
      if (mode === "missing-ack") assert.ok(error.close.issues.includes("cancel_timeout"));
      if (mode === "wrong-id" || mode === "wrong-bundle") assert.ok(error.close.issues.length);
      return true;
    });
    assert.equal(p.writes.filter(m => m.method === "task/cancel").length, mode === "no-acceptance" ? 0 : 1);
    assert.ok(!p.events.includes("capture"));
  });
}

test("remote failure remains primary through a secondary close failure", async () => {
  const p = peer();
  p.respond = ({ method, id }) => {
    if (method !== "task/execute") return false;
    p.send(reply(id, accepted.result), failed);
    return true;
  };
  p.owner.confirmStopped = async () => false;
  await assert.rejects(execute(p), error => {
    assert.equal(error.code, failed.params.error.code);
    assert.equal(error.terminal, "failed");
    assert.equal(error.remoteCategory, "dependency");
    assert.equal(error.close.stopped, false);
    return true;
  });
});

for (const mode of ["duplicate", "unaccepted", "wrong-task", "sequence", "wrong-response", "truncation", "extra-response"]) {
  test("reject " + mode + " even when an earlier result was valid", async () => {
    const p = peer();
    p.options.cancelGraceMs = 10;
    p.respond = ({ method, id }) => {
      if (method !== "task/execute") return false;
      const start = reply(id, accepted.result);
      if (mode === "unaccepted") p.send(progress);
      else if (mode === "wrong-response") p.send(reply(Number(id), accepted.result));
      else if (mode === "sequence") p.send(start, progress, progress);
      else if (mode === "wrong-task") p.send(start, notification("task/cancelled", { task_id: "bad", reason: "bad" }));
      else return false;
      return true;
    };
    if (mode === "duplicate") p.tail = () => p.send(completed);
    if (mode === "truncation") p.tail = () => p.owner.stdout.write("Content-Length: 5\r\n\r\n{");
    if (mode === "extra-response") p.tail = () => p.send(reply("1", hello));
    await assert.rejects(execute(p), error => error.category === "protocol");
  });
}


test("cancel inside the pre-execution input check does not dispatch", async () => {
  const p = peer();
  p.options.recheck = async () => p.controller.abort();
  await assert.rejects(execute(p), { category: "cancelled" });
  assert.ok(!p.writes.some(m => m.method === "task/execute" || m.method === "task/cancel"));
});

test("progress callback faults stop the batch even when completion follows in the same chunk", async () => {
  const p = peer();
  await assert.rejects(execute(p, () => { throw Error("private message"); }),
    error => error.phase === "progress" && error.terminal === "completed" && !error.message.includes("private"));
  assert.ok(!p.events.includes("capture"));
});

test("an async progress callback cannot outlive a successful operation", async () => {
  const p = peer();
  await assert.rejects(execute(p, () => new Promise(() => {})),
    error => error.code === "async_progress_sink" && error.close.callbacksPending);
});

test("a pending stage callback leaves the recovery handle with the owner", async () => {
  const p = peer();
  const release = Promise.withResolvers();
  p.stage.capture = async () => {
    p.controller.abort();
    return release.promise;
  };
  await assert.rejects(execute(p), error => error.close.callbacksPending && error.close.stopped);
  release.resolve({});
});

for (const mode of ["duplicate-task", "late-task", "valid-reuse"]) {
  test("two executions in one private session: " + mode, async () => {
    const p = peer();
    p.options.cancelGraceMs = 20;
    let plans = 0;
    p.respond = ({ id, method }) => {
      if (method === "task/plan" && ++plans === 2) {
        p.send(reply(id, { ...planned.result, plan_id: "second.plan" }));
        return true;
      }
      if (method !== "task/execute" || plans !== 2 || mode === "duplicate-task") return false;
      const task_id = "second.task";
      const second = { ...completed, params: { ...completed.params, task_id,
        bundle: { ...completed.params.bundle, task_id } } };
      p.send(reply(id, { task_id, state: "accepted" }), mode === "late-task" ? completed : second);
      return true;
    };
    const result = withMachine(p.options, async session => {
      await session.execute(await plan(session, p.stage), "authorized");
      const second = await plan(session, { ...p.stage, root: p.stage.root + "-2" });
      return session.execute(second, "authorized");
    });
    if (mode === "valid-reuse") assert.equal((await result).bundle.task_id, "second.task");
    else await assert.rejects(result, { category: "protocol" });
  });
}

test("exact 2.1 view records incompatibility without retrying 2.0", async () => {
  const p = peer();
  p.options.view = "2.1";
  p.respond = ({ id, params }) => {
    p.send({ jsonrpc: "2.0", id, error: { code: -32602, message: "Unsupported", data: {
      phase: "initialize", code: "incompatible_protocol", received_protocol: params.protocol,
      supported_protocol: hello.protocol, server: hello.server,
    } } });
    return true;
  };
  await assert.rejects(execute(p), error => {
    assert.equal(error.category, "negotiation");
    assert.equal(error.negotiation.sent_protocol.minor, 1);
    assert.equal(error.negotiation.supported_protocol.minor, 0);
    return true;
  });
  assert.equal(p.writes.length, 1);
});

for (const phase of ["initialize", "capability/list", "close"]) {
  test("elapsed monotonic deadline wins even when timers have not fired: " + phase, async () => {
    const p = peer();
    let now = 0;
    Object.assign(p.options, { now: () => now, deadline: 1000, queryTimeoutMs: 200 });
    p.respond = message => {
      if (message.method === phase) now = 300;
    };
    if (phase === "close") p.tail = () => { now = 1001; };
    await assert.rejects(withMachine(p.options, s => s.query("capability/list", {})),
      { category: "timeout", phase });
    assert.ok(p.events.includes("confirm"));
  });
}

for (const [field, value, code] of [
  ["server", { ...hello.server, name: "other" }, "unexpected_server"],
  ["protocol", { ...hello.protocol, minor: 1 }, "unexpected_protocol"],
  ["artifact_bundle_schema", "other", "unexpected_bundle_schema"],
]) {
  test("handshake reports " + code, async () => {
    const p = peer();
    p.respond = ({ id }) => p.send(reply(id, { ...hello, [field]: value }));
    await assert.rejects(execute(p), { category: "negotiation", code });
    assert.equal(p.writes.length, 1);
  });
}

test("expired stage check prevents plan writes", async () => {
  const p = peer();
  let now = 0;
  Object.assign(p.options, { now: () => now, deadline: 1000, queryTimeoutMs: 50 });
  p.stage.checkEmpty = async () => { now = 60; };
  await assert.rejects(execute(p), { category: "timeout", phase: "task/plan" });
  assert.deepEqual(p.writes.map(m => m.method), ["initialize", "capability/list"]);
});

test("a rejected second execution never inherits a previous completion", async () => {
  const p = peer();
  let checks = 0;
  p.options.recheck = async () => {
    if (++checks === 2) throw Object.assign(Error(), { code: "EACCES" });
  };
  await assert.rejects(withMachine(p.options, async s => {
    const first = await plan(s, p.stage);
    await s.execute(first, "confirmed");
    p.respond = ({ method, id }) => method === "task/plan" &&
      p.send(reply(id, { ...planned.result, plan_id: "second" }));
    const next = await plan(s, { ...p.stage, root: p.stage.root + "-second" });
    await s.execute(next, "confirmed");
  }), { phase: "task/execute", code: "permission_denied", terminal: undefined });
  assert.equal(p.writes.filter(m => m.method === "task/execute").length, 1);
});

for (const code of ["capability_unavailable", "file_not_found", "input_integrity_mismatch", "file_unreadable", "private-path"]) {
  test("inspect exposes only stable reasons: " + code, async () => {
    const p = peer();
    p.respond = ({ method, id }) => method === "file/inspect" &&
      p.send({ jsonrpc: "2.0", id, error: { code: -32603, message: "failed", data: { code } } });
    await assert.rejects(withMachine(p.options, s => s.query("file/inspect", { input: request.params.inputs[0] })),
      { category: "rpc", code: code === "private-path" ? "rpc_error" : code });
  });
}

test("refreshing the catalog invalidates earlier descriptors", async () => {
  const p = peer();
  await assert.rejects(withMachine(p.options, async session => {
    const { capabilities } = await session.query("capability/list", {});
    await session.query("capability/list", {});
    const { inputs, options } = request.params;
    await session.plan({ capability: capabilities[0], inputs, options }, p.stage);
  }), { code: "unknown_capability" });
  assert.ok(!p.writes.some(m => m.method === "task/plan"));
});

for (const before of [true, false]) {
  test("failed cancel write skips both grace periods, early abort " + before, { timeout: 1500 }, async () => {
    const p = peer();
    Object.assign(p.options, { cancelGraceMs: 3000, closeTimeoutMs: 3000 });
    p.respond = ({ method, id }) => {
      if (method === "task/execute") {
        if (before) p.controller.abort();
        p.send(reply(id, accepted.result), progress);
        return true;
      }
      if (method === "task/cancel") throw Object.assign(Error(), { code: "EPIPE" });
      return false;
    };
    const end = p.owner.endInput;
    p.owner.endInput = () => new Promise(() => {});
    p.owner.terminate = async () => { p.events.push("terminate"); await end(); };
    await assert.rejects(execute(p, () => p.controller.abort()), error => {
      assert.equal(error.category, "cancelled");
      assert.equal(error.terminal, "unconfirmed");
      assert.ok(error.close.terminated && error.close.stopped);
      assert.ok(!error.close.issues.some(code => code.endsWith("_timeout")));
      return true;
    });
    assert.equal(p.events.filter(v => v === "terminate").length, 1);
  });
}

test("capture stops between files when the monotonic clock expires", async () => {
  const p = peer();
  let now = 0;
  Object.assign(p.options, { now: () => now, deadline: 1000 });
  const capture = p.stage.capture;
  p.stage.capture = async (...args) => {
    const result = await capture(...args);
    now = 1001;
    return result;
  };
  await assert.rejects(execute(p), { category: "timeout", code: "deadline_exceeded", terminal: "completed" });
  assert.equal(p.events.filter(event => event === "capture").length, 1);
});

for (const mode of ["valid", "wrong-segment", "wrong-source", "leak"]) {
  test("segment errors stay tied to the declared note: " + mode, async () => {
    const p = peer();
    p.options.view = "2.1";
    p.options.sourceLength = () => 6;
    const input = { ...request.params.inputs[0], input_id: "note", logical_path: "note.md",
      kind: "document", role: "source", media_type: "text/markdown", size_bytes: 6 };
    const source = { input_id: "note", sha256: input.sha256, encoding: "utf-8",
      coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive" };
    const details = { source, locations: [{ segment_id: "s1", range: { start: 1, end: 4 } }] };
    if (mode === "wrong-segment") details.locations[0].segment_id = "s2";
    if (mode === "wrong-source") source.input_id = "other";
    if (mode === "leak") details.privatePath = "private";
    p.respond = ({ method, id, params }) => {
      if (method === "initialize") return p.send(reply(id, { ...hello, protocol: params.protocol }));
      if (method === "capability/list") return p.send(reply(id, fixture("markdown-bound.response").result));
      if (method === "task/plan") return p.send({ jsonrpc: "2.0", id,
        error: { code: -32602, message: "invalid", data: { task_error: { category: "invalid_request",
          code: "segment_unclosed_fence", message: "private", retryable: false, details } } } });
    };
    await assert.rejects(withMachine(p.options, async session => {
      const { capabilities } = await session.query("capability/list", {});
      return session.plan({ capability: capabilities[0], inputs: [input], options: {
        markdown_extensions: { input: { structural_tables: false } },
        template_name: "template.docx." + "b".repeat(64),
        source_segments: [{ id: "s1", range: { start: 0, end: 6 }, sha256: input.sha256 }],
      } }, p.stage);
    }), error => {
      assert.ok(!JSON.stringify(error).includes("private"));
      assert.equal(p.writes.at(-1).method, "task/plan");
      assert.deepEqual(error.segmentEvidence, mode === "valid" ? details : undefined);
      if (mode === "valid") assert.ok(Object.isFrozen(error.segmentEvidence.locations[0].range));
      return true;
    });
  });
}

test("verified failed-task diagnostics survive shutdown", async () => {
  const p = peer();
  p.options.sourceLength = () => 4;
  const { input_id, sha256 } = request.params.inputs[0];
  const note = { severity: "error", code: "sample", message: "Check source",
    evidence_schema: "docwen.machine.diagnostic_evidence.v1", source: {
      input_id, sha256, encoding: "utf-8", coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive",
    }, range: { start: 0, end: 2 } };
  p.respond = ({ method, id }) => method === "task/execute" &&
    p.send(reply(id, accepted.result), { ...failed, params: { ...failed.params, diagnostics: [note] } });
  await assert.rejects(execute(p), error => {
    assert.equal(error.terminal, "failed");
    assert.deepEqual(JSON.parse(JSON.stringify(error.diagnostics)), [note]);
    assert.ok(Object.isFrozen(error.diagnostics[0].range));
    return true;
  });
});

const sha256 = data => createHash("sha256").update(data).digest("hex");
const analysisBytes = readFileSync(new URL("../../../contracts/fixtures/valid/markdown-resource-requests.json", import.meta.url));
const analysisFile = JSON.parse(analysisBytes);
const docxBytes = Buffer.from("bound output");

function markdownPeer(mode) {
  const p = peer();
  p.options.view = "2.1";
  const discovery = fixture("markdown-bound.response").result;
  const [scan, convert] = discovery.capabilities;
  p.respond = ({ method, id, params }) => {
    if (method === "initialize") {
      p.send(reply(id, { ...hello, protocol: params.protocol }));
    } else if (method === "capability/list") {
      p.send(reply(id, discovery));
    } else if (method === "task/plan") {
      const bound = params.capability_id === convert.capability_id;
      const markdown_extensions = structuredClone(analysisFile.markdown_extensions);
      if (bound && mode === "effective dialect") markdown_extensions.input.typed_endnotes = true;
      p.send(reply(id, {
        plan_id: bound ? "plan.export" : "plan.scan", capability_id: params.capability_id,
        output_shape: (bound ? convert : scan).output_shape, warnings: [], limitations: [],
        requires_confirmation: bound,
        effective_options: { heading_merge_mode: "punct_required", ...params.options, markdown_extensions },
      }));
    } else if (method === "task/execute") {
      const bound = params.plan_id === "plan.export";
      const bytes = bound ? docxBytes : analysisBytes;
      const task_id = bound ? "task.export" : "task.scan";
      const locator = bound ? "export.docx" : "analysis.json";
      const { bundle } = completed.params;
      const artifact = { ...bundle.artifacts[0], locator, logical_path: locator, suggested_name: locator,
        media_type: (bound ? convert : scan).output_media_types[0], size_bytes: bytes.length, sha256: sha256(bytes) };
      p.send(reply(id, { state: "accepted", task_id }), notification("task/completed", {
        task_id, metrics: { ...completed.params.metrics, output_bytes: bytes.length },
        bundle: { ...bundle, task_id, bundle_id: "bundle." + task_id, artifacts: [artifact], relations: [] },
      }));
    } else return false;
    return true;
  };
  return p;
}

function markdownStage(root, bytes) {
  return {
    root, async checkEmpty() {},
    async capture(locator) {
      return { identity: locator, bytes: bytes.length, sha256: sha256(bytes), handle: { bytes } };
    },
  };
}

async function exportMarkdown(session, mode) {
  const { capabilities: [scan, convert] } = await session.query("capability/list", {});
  const text = "😀e\u0301\r\n![图](a.png)";
  const source = { input_id: "source", role: "source", kind: "document", media_type: "text/markdown",
    locator: { kind: "local_path", path: "/private/note.md" }, logical_path: "note.md",
    size_bytes: Buffer.byteLength(text), sha256: sha256(text) };
  const image = { input_id: "image", role: "linked_resource", kind: "resource", media_type: "image/png",
    locator: { kind: "local_path", path: "/private/a.png" }, logical_path: "a.png", size_bytes: 3, sha256: sha256("png") };
  const snapshot = await verifyText(source, text, { sha256, maxBytes: 1024 });
  const shared = { template_name: analysisFile.consumption.template_id, markdown_extensions: { input: {} },
    source_segments: analysisFile.source_segments };
  // An independently verified file is insufficient without a successful analysis in this session.
  let bytes = analysisBytes;
  let artifact = { sha256: sha256(bytes), size_bytes: bytes.byteLength };
  let effective = { ...shared, markdown_extensions: analysisFile.markdown_extensions };
  if (mode !== "no analysis") {
    const first = await session.plan({ capability: scan, inputs: [source], options: shared },
      markdownStage("/private/scan", analysisBytes));
    const scanned = await session.execute(first, "authorized");
    artifact = scanned.bundle.artifacts.find(file => file.artifact_id === scanned.bundle.entries[0].artifact_id);
    bytes = scanned.captures.get(artifact.artifact_id).handle.bytes;
    effective = first.effective_options;
  }
  const analysis = await parseMarkdownAnalysis(bytes, snapshot, effective, { sha256, artifact });
  const bindings = buildMarkdownBindings(analysis, [{ id: "r1", input_id: "image" }], [image]);
  const options = { ...structuredClone(shared), proofread: { enable_typos_rule: true }, resource_bindings: bindings };
  const next = structuredClone(source);
  if (mode === "template") options.template_name = "template.docx." + "f".repeat(64);
  if (mode === "sparse dialect") options.markdown_extensions.input.typed_endnotes = false;
  if (mode === "source locator") next.locator.path = "/private/other.md";
  if (mode === "analysis digest") options.resource_bindings = { ...bindings, analysis_sha256: "0".repeat(64) };
  if (mode === "source digest") {
    // Keep every field of this request internally consistent except its link to the earlier analysis.
    next.sha256 = sha256(text.replace("a.png", "b.png"));
    options.source_segments[0].sha256 = next.sha256;
    options.resource_bindings = { ...bindings, source: { ...bindings.source, sha256: next.sha256 } };
  }
  const second = await session.plan({ capability: convert, inputs: [next, image], options },
    markdownStage("/private/export", docxBytes));
  return session.execute(second, "confirmed");
}

for (const mode of ["same source", "template", "sparse dialect", "effective dialect", "source locator",
  "source digest", "analysis digest", "no analysis"]) {
  test("2.1 bound export checks the session analysis: " + mode, async () => {
    const p = markdownPeer(mode);
    const result = withMachine(p.options, session => exportMarkdown(session, mode));
    if (mode === "same source") {
      const output = await result;
      assert.equal(output.captures.get(output.bundle.entries[0].artifact_id).handle.bytes, docxBytes);
    } else {
      await assert.rejects(result, { code: "markdown_analysis_mismatch" });
    }
    const expected = ["initialize", "capability/list"];
    if (mode !== "no analysis") expected.push("task/plan", "task/execute");
    if (mode === "same source" || mode === "effective dialect") expected.push("task/plan");
    if (mode === "same source") expected.push("task/execute");
    assert.deepEqual(p.writes.map(message => message.method), expected);
    assert.deepEqual(p.events.slice(-2), ["end", "confirm"]);
  });
}

test("same-turn abort still closes the acquired owner", async () => {
  const p = peer();
  const running = execute(p);
  p.controller.abort();
  await assert.rejects(running, error => {
    assert.equal(error.category, "cancelled");
    assert.equal(error.close.stopped, true);
    return true;
  });
  assert.deepEqual(p.events, ["start", "end", "confirm"]);
  assert.deepEqual(p.writes, []);
});

for (const [error, category] of [
  [new MarkdownError("markdown_policy_mismatch"), "integrity"],
  [new TextError("source_encoding"), "integrity"],
  [new ProofreadError("proofread_report_limit"), "limit"],
  [Object.assign(Error("host path"), { code: "source_encoding" }), "host"],
]) {
  test("work error retains only verified library codes: " + error.name, async () => {
    const p = peer();
    await assert.rejects(withMachine(p.options, async () => { throw error; }),
      { category, phase: "work", code: category === "host" ? "host_error" : error.code });
  });
}

for (const phase of ["work", "task/plan"]) {
  test("synchronous callback time consumes the " + phase + " budget", async t => {
    t.mock.timers.enable({ apis: ["setTimeout"] });
    const p = peer();
    const waiting = Promise.withResolvers();
    const late = Promise.withResolvers();
    const prefix = () => {
      t.mock.timers.tick(120);
      waiting.resolve();
      return late.promise;
    };
    Object.assign(p.options, { now: () => 0, deadline: phase === "work" ? 180 : 900, queryTimeoutMs: 180 });
    p.stage.checkEmpty = prefix;
    const result = withMachine(p.options, phase === "work" ? prefix : session => plan(session, p.stage));
    const checked = assert.rejects(result, { category: "timeout", phase });
    await waiting.promise;
    t.mock.timers.tick(60);
    await new Promise(resolve => setImmediate(resolve));
    assert.ok(p.events.includes("end"));
    late.reject(Error("late rejection"));
    await checked;
  });
}
