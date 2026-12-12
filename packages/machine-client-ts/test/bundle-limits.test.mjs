import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { capture, diagnostics } from "../dist/bundle.js";

for (const [capability_id, media_type, maximum] of [
  ["analyze.markdown_source.resources", "application/vnd.docwen.markdown-resource-requests+json", 8 * 1024 * 1024],
  ["validate.markdown", "application/json", 16 * 1024 * 1024],
]) {
  test(capability_id + " intersects the parser and host limits before opening the artifact", async () => {
    const fixture = new URL("../../../contracts/fixtures/valid/artifact-bundle.image-md.json", import.meta.url);
    const bundle = JSON.parse(readFileSync(fixture, "utf8"));
    const report = capability_id === "validate.markdown";
    const kind = report ? "resource" : "document";
    bundle.artifacts.length = 1;
    bundle.relations.length = 0;
    const artifact = Object.assign(bundle.artifacts[0], { kind, media_type });
    bundle.entries[0].role = report ? "supplementary" : "primary";
    const completed = { bundle, task_id: bundle.task_id, diagnostics: [],
      metrics: { duration_ms: 1, input_bytes: 1, output_bytes: maximum } };
    const calls = [];
    const limits = { artifacts: 1, entries: 1, relations: 0, artifactBytes: maximum + 1, totalBytes: maximum + 1 };
    const context = {
      server: { version: bundle.producer.product_version }, taskId: bundle.task_id,
      limits, signal: new AbortController().signal,
      request: { inputs: [], capability: { capability_id, output_media_types: [media_type] } },
      plan: { capability_id, output_shape: { cardinality: "one", artifact_kinds: [kind],
        relation_types: [], atomic_bundle: true } },
      stage: { root: "/private", async capture(locator, bytes) {
        calls.push(bytes);
        return { identity: locator, bytes, sha256: artifact.sha256, handle: {} };
      } },
    };
    artifact.size_bytes = maximum + 1;
    await assert.rejects(capture(completed, context), { code: "bundle_limit" });
    artifact.size_bytes = maximum;
    for (const key of ["artifactBytes", "totalBytes"]) {
      limits[key] = maximum - 1;
      await assert.rejects(capture(completed, context), { code: "bundle_limit" });
      limits[key] = maximum;
    }
    assert.deepEqual(calls, []);
    await capture(completed, context);
    assert.deepEqual(calls, [maximum]);
  });
}

test("diagnostic edits follow Core's previous-end ordering even at a shared insertion point", () => {
  const source = { input_id: "s", sha256: "a".repeat(64), encoding: "utf-8",
    coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive" };
  const insert = { range: { start: 1, end: 1 }, replacement: "+" };
  const replace = { range: { start: 1, end: 2 }, replacement: "x" };
  const validate = edits => diagnostics([{
    severity: "warning", code: "example", message: "Check",
    evidence_schema: "docwen.machine.diagnostic_evidence.v1", source, range: replace.range,
    fixes: [{ fix_id: "fix", edits }],
  }], [{ input_id: source.input_id, sha256: source.sha256, size_bytes: 2 }], undefined, () => 2);
  assert.doesNotThrow(() => validate([insert, replace]));
  assert.doesNotThrow(() => validate([insert, insert, replace]));
  assert.throws(() => validate([replace, insert]), { code: "invalid_diagnostic" });
  assert.throws(() => validate([{ ...insert, replacement: "" }, replace]), { code: "invalid_diagnostic" });
});
