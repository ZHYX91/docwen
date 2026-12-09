import assert from "node:assert/strict";
import { spawn, spawnSync } from "node:child_process";
import { once } from "node:events";
import { cp, mkdir, readFile, readdir, writeFile } from "node:fs/promises";
import path from "node:path";
import { setTimeout as sleep } from "node:timers/promises";

const [executable, assets, fixtures, root, evidence, core] = process.argv.slice(2).map(argument => path.resolve(argument));
assert.ok(core && process.env.DISPLAY, "Run the isolated Electron test under its own Xvfb display");
const profile = path.join(root, "profile");
const vault = path.join(root, "vault");
const configuration = path.join(vault, ".obsidian");
const plugin = path.join(configuration, "plugins/docwen-assistant");
const output = path.join(root, "exports");
await mkdir(root);
for (const directory of [profile, plugin, output]) await mkdir(directory, { recursive: true });
for (const asset of ["main.js", "manifest.json", "styles.css"]) {
  await cp(path.join(assets, asset), path.join(plugin, asset));
}
await writeFile(path.join(plugin, "data.json"), JSON.stringify({
  language: "en", docwenConnectionMode: "manual", docwenCliPath: core,
}));
await writeFile(path.join(configuration, "community-plugins.json"), JSON.stringify(["docwen-assistant"]));
await writeFile(path.join(profile, "obsidian.json"), JSON.stringify({
  vaults: { "6669787475726573": { path: vault, ts: 1, open: true } }, updateDisabled: true, disableGpu: true,
}));
const note = "Assistant fixture.md";
const notePath = path.join(vault, note);
const original = [await readFile(path.join(fixtures, "inline.md"), "utf8"),
  (await readFile(path.join(fixtures, "linked.md"), "utf8")).replace("(probe.png)", "(assets/probe.png)"),
  await readFile(path.join(fixtures, "navigation.md"), "utf8")].join("\n\n");
const revised = process.env.DOCWEN_CHECK_LATE_EDIT === "1"
  ? original + "\n\nEdited during template selection.\n"
  : original;
await writeFile(notePath, original);
await mkdir(path.join(vault, "assets"));
await cp(path.join(fixtures, "probe.png"), path.join(vault, "assets/probe.png"));

const browser = spawn(executable, ["--no-sandbox", "--disable-gpu", "--disable-dev-shm-usage",
  "--remote-debugging-address=127.0.0.1", "--remote-debugging-port=9222", `--user-data-dir=${profile}`],
  { stdio: ["ignore", "pipe", "pipe"] });
let diagnostic = "";
for (const stream of [browser.stdout, browser.stderr]) stream.on("data", chunk => {
  diagnostic = (diagnostic + chunk.toString()).slice(-5000);
});
let launchError;
browser.on("error", error => { launchError = error; });
const endpoint = "http://127.0.0.1:9222/json/list";

async function until(probe, label, timeout = 60000) {
  const deadline = Date.now() + timeout;
  while (Date.now() < deadline) {
    if (launchError) throw launchError;
    const value = await probe();
    if (value) return value;
    await sleep(120);
  }
  throw new Error(`Timed out waiting for ${label}`);
}

async function connect(url) {
  const socket = new WebSocket(url);
  await new Promise((resolve, reject) => {
    socket.addEventListener("open", resolve, { once: true });
    socket.addEventListener("error", reject, { once: true });
  });
  let sequence = 0;
  const pending = new Map();
  socket.addEventListener("message", event => {
    const reply = JSON.parse(event.data);
    const handler = pending.get(reply.id);
    if (!handler) return;
    pending.delete(reply.id);
    clearTimeout(handler.timer);
    if (reply.error) handler.reject(new Error(reply.error.message));
    else handler.resolve(reply.result);
  });
  socket.addEventListener("close", () => {
    for (const { reject, timer } of pending.values()) {
      clearTimeout(timer);
      reject(new Error("Obsidian renderer closed"));
    }
    pending.clear();
  });
  function call(method, params = {}) {
    const id = ++sequence;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        pending.delete(id);
        reject(new Error(`Obsidian renderer did not finish ${method}`));
      }, 25000);
      pending.set(id, { resolve, reject, timer });
      socket.send(JSON.stringify({ id, method, params }));
    });
  }
  return {
    call, close: () => socket.close(),
    async evaluate(expression) {
      const result = await call("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true, userGesture: true });
      if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description ?? result.exceptionDetails.text);
      return result.result.value;
    },
  };
}

async function nativeFolder() {
  const xdo = (...arguments_) => spawnSync("xdotool", arguments_, { timeout: 4000, encoding: "utf8" });
  const dialog = () => xdo("search", "--onlyvisible", "--name", "^DocWen — DOCX — Choose output folder$").stdout?.trim();
  const id = await until(dialog, "the native DocWen folder chooser", 25000);
  const send = (...arguments_) => {
    const result = xdo(...arguments_);
    assert.equal(result.status, 0, result.stderr || String(result.error));
  };
  send("windowfocus", "--sync", id);
  send("key", "--clearmodifiers", "ctrl+l");
  await sleep(150);
  send("type", "--clearmodifiers", output);
  for (const key of ["Return", "Return", "alt+o", "alt+o"]) {
    if (dialog() !== id) break;
    send("key", "--clearmodifiers", key);
    await sleep(600);
  }
  await until(() => dialog() !== id, "the native chooser to confirm the disposable output directory", 5000);
}

let session;
try {
  session = await until(async () => {
    try {
      const pages = await (await fetch(endpoint, { signal: AbortSignal.timeout(3500) })).json();
      for (const page of pages.filter(item => item.type === "page" && item.webSocketDebuggerUrl)) {
        const candidate = await connect(page.webSocketDebuggerUrl);
        try {
          if (await candidate.evaluate("Boolean(globalThis.app?.workspace?.layoutReady)")) return candidate;
        } catch { /* The first renderer may be replaced during startup. */ }
        candidate.close();
      }
    } catch { /* Electron can briefly replace the first renderer. */ }
  }, "the disposable Obsidian Vault");
  const evaluate = expression => session.evaluate(expression);
  await until(() => evaluate(`(() => {
    if (app.plugins.plugins["docwen-assistant"]) return true;
    const trust = [...document.querySelectorAll(".modal button")]
      .find(button => button.textContent.trim() === "Trust author and enable plugins");
    if (trust && !trust.disabled) trust.click();
    return false;
  })()`), "the original Assistant plugin to finish loading");
  assert.ok(await evaluate(`(async () => {
    app.setting.close();
    const file = app.vault.getFileByPath(${JSON.stringify(note)});
    if (!file) return false;
    const leaf = app.workspace.getLeaf(false);
    await leaf.openFile(file, { active: true, state: { mode: "source" } });
    app.workspace.setActiveLeaf(leaf, { focus: true });
    return app.commands.executeCommandById("docwen-assistant:open-assistant-sidebar");
  })()`));
  await until(() => evaluate(`(() => {
    const action = document.querySelector('[data-docwen-view-key="export-docx"]');
    if (!action || action.disabled || action.getClientRects().length === 0) return false;
    action.click();
    return true;
  })()`), "Assistant's visible Word export action");
  if (revised !== original) {
    await until(() => evaluate('Boolean(document.querySelector(".suggestion-item"))'), "the open template picker");
    assert.ok(await evaluate(`(async () => {
      const file = app.vault.getFileByPath(${JSON.stringify(note)});
      if (!file) return false;
      await app.vault.modify(file, ${JSON.stringify(revised)});
      return (await app.vault.read(file)) === ${JSON.stringify(revised)};
    })()`));
  }
  await until(() => evaluate(`(() => {
    const template = [...document.querySelectorAll(".suggestion-item")]
      .find(item => item.textContent.includes("English General Template"));
    if (!template) return false;
    template.click();
    return true;
  })()`), "the real Core template selector");
  await nativeFolder();
  const values = await until(() => evaluate(`(() => {
    const preview = document.querySelector(".docwen-export-summary");
    return preview ? [...preview.querySelectorAll("dd")].map(row => row.textContent.trim()) : null;
  })()`), "the Assistant export confirmation");
  assert.ok(values.includes(note) && values.includes("DOCX") && values.includes(output), JSON.stringify(values));
  const screenshot = await session.call("Page.captureScreenshot", { format: "png" });
  await writeFile(path.join(evidence, "assistant-review.png"), Buffer.from(screenshot.data, "base64"));
  assert.ok(await evaluate(`(() => {
    const confirm = document.querySelector(".docwen-export-summary")?.closest(".modal")?.querySelector("button.mod-cta");
    if (!confirm || confirm.disabled) return false;
    confirm.click();
    return true;
  })()`));
  await until(() => evaluate(`Array.from(document.querySelectorAll(".notice")).some(notice =>
    notice.textContent.includes("Exported: "))`), "the export completion notice");
  const files = (await readdir(output)).filter(name => name.endsWith(".docx"));
  assert.equal(files.length, 1);
  assert.equal(await readFile(notePath, "utf8"), revised);
  await cp(path.join(output, files[0]), path.join(evidence, "assistant.docx"));
} catch (error) {
  if (session) {
    const shot = await session.call("Page.captureScreenshot", { format: "png" }).catch(() => null);
    if (shot) await writeFile(path.join(evidence, "assistant-failure.png"), Buffer.from(shot.data, "base64"));
  }
  console.error(diagnostic);
  throw error;
} finally {
  if (browser.exitCode === null && browser.signalCode === null && !launchError) {
    const exited = once(browser, "exit");
    if (session) await session.evaluate("setTimeout(() => window.close(), 50); true").catch(() => {});
    if (!await Promise.race([exited, sleep(5000, false)])) {
      browser.kill();
      if (!await Promise.race([exited, sleep(5000, false)])) browser.kill("SIGKILL");
      await exited;
    }
  }
  session?.close();
}
