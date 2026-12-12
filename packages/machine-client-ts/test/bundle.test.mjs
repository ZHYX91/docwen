import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import test from "node:test";
import { capture, captureValidated, diagnostics, validateCompleted } from "../dist/bundle.js";
import { validateGraph } from "../dist/bundle-graph.js";

const contract = path => JSON.parse(readFileSync(new URL("../../../contracts/" + path, import.meta.url), "utf8"));
const limits = { artifacts: 64, entries: 64, relations: 100, artifactBytes: 1 << 20, totalBytes: 1 << 24 };
const fixtures = contract("conformance-manifest.json").fixtures.filter(row => row.document_type === "bundle");
assert.ok(fixtures.some(row => row.expect === "valid"));
assert.ok(fixtures.some(row => row.expect === "invalid_schema"));
assert.ok(fixtures.some(row => row.expect === "invalid_semantic"));

for (const { path, expect } of fixtures) {
  test(expect + " " + path, () => {
    const value = contract(path);
    if (expect === "valid") assert.equal(validateGraph(value, limits), value);
    else assert.throws(() => validateGraph(value, limits), { code: "invalid_bundle", validation: expect });
  });
}

function scenario(physical = false) {
  const bundle = contract(physical ? "fixtures/valid/artifact-bundle.ocr.json" : "fixtures/valid/artifact-bundle.image-md.json");
  const bytes = new Map();
  for (const artifact of bundle.artifacts) {
    const data = Buffer.from(artifact.size_bytes ? artifact.artifact_id : "");
    artifact.size_bytes = data.length;
    artifact.sha256 = createHash("sha256").update(data).digest("hex");
    bytes.set(artifact.locator, data);
  }
  const completed = {
    task_id: bundle.task_id, sequence: 1, bundle,
    diagnostics: physical ? [{ severity: "warning", code: "resource_page_unresolved", message: "No page",
      artifact_id: "resource.unresolved.5" }] : [],
    metrics: { duration_ms: 5, input_bytes: 17, output_bytes: [...bytes.values()].reduce((n, b) => n + b.length, 0) },
  };
  const calls = [];
  const controller = new AbortController();
  const capability_id = physical ? "convert.pdf.to_markdown" : "convert.png.to_ocr_markdown";
  const output_shape = {
    cardinality: "many", artifact_kinds: ["document", "fragment", "resource"], atomic_bundle: true,
    relation_types: physical ? ["fragment_of", "resource_of"] : ["fragment_of", "resource_of", "derived_from"],
    ...(physical ? { relation_payloads: ["page_fragment", "page_resource"] } : {}),
  };
  const context = {
    server: { name: "DocWen", version: bundle.producer.product_version },
    taskId: bundle.task_id, limits: { ...limits }, signal: controller.signal,
    plan: { capability_id, output_shape, effective_options: { recognize_text: true } },
    request: { inputs: [], capability: { capability_id, output_shape, output_media_types: ["text/markdown"] } },
    stage: {
      root: "/private",
      async capture(locator, maxBytes, signal) {
        calls.push(locator);
        assert.equal(signal, controller.signal);
        const data = bytes.get(locator);
        assert.equal(data.length, maxBytes);
        return { identity: locator, bytes: data.length, sha256: createHash("sha256").update(data).digest("hex"),
          handle: Buffer.from(data) };
      },
    },
  };
  return { completed, context, calls, controller, bundle };
}

for (const kind of ["document", "fragment"]) {
  test(`document-node Markdown ${kind} requires an exact parent and stem match`, () => {
    for (const path of ["wrong.md", "foo/bar.md", "root/foo/Foo.md", "foo/foo.txt", ".md"]) {
      const { completed, context, bundle } = scenario();
      bundle.artifacts.find(item => item.kind === kind).logical_path = path;
      assert.throws(() => validateCompleted(completed, context),
        { code: "invalid_bundle", validation: "invalid_semantic" }, path);
    }
  });
}

test("Markdown node suffix is case-insensitive and ordinary layouts allow flat files", () => {
  const { completed, context, bundle } = scenario();
  bundle.artifacts[0].logical_path = "photo/photo.MD";
  bundle.artifacts[1].logical_path = "photo/part.one/part.one.Md";
  validateCompleted(completed, context);
  bundle.layout_schema = "docwen.artifact_layout.v1";
  bundle.artifacts[0].logical_path = "wrong.md";
  bundle.artifacts[1].logical_path = "foo/bar.md";
  validateCompleted(completed, context);
});

test("late completions still require valid metadata, without stage access or cancellation checks", async () => {
  const { context, controller, completed, calls } = scenario(true);
  const { stage, signal, ...validation } = context;
  controller.abort();
  const result = validateCompleted(completed, validation);
  assert.deepEqual(result.bundle, completed.bundle);
  assert.deepEqual(result.metrics, completed.metrics);
  assert.deepEqual(result.diagnostics, completed.diagnostics);
  assert.ok(!("captures" in result));
  await assert.rejects(captureValidated(result, stage, signal), { name: "AbortError" });
  completed.bundle.entries[0].ordinal = 23;
  assert.throws(() => validateCompleted(completed, validation), { code: "invalid_bundle" });
  await assert.rejects(capture(completed, context), { name: "AbortError" });
  assert.deepEqual(calls, []);
});

test("capture authenticates every private copy including empty OCR pages", async () => {
  const { completed, context, calls, bundle } = scenario(true);
  const result = await capture(completed, context);
  assert.deepEqual(calls, bundle.artifacts.map(a => a.locator));
  assert.equal(result.captures.size, bundle.artifacts.length);
  assert.equal(result.captures.get("fragment.page.2").bytes, 0);
  assert.deepEqual(result.diagnostics, completed.diagnostics);
});

test("published metadata and capture map are immutable while opaque handles stay host-owned", async () => {
  const { completed, context, bundle } = scenario(true);
  const originals = [];
  const captureFile = context.stage.capture;
  context.stage.capture = async (...args) => {
    const copy = await captureFile(...args);
    originals.push(copy);
    return copy;
  };
  Object.freeze(bundle); // A shallow freeze alone must not hide mutable children.
  const validated = validateCompleted(completed, context);
  assert.ok(Object.isFrozen(validated));
  const id = bundle.artifacts[0].artifact_id;
  const locator = bundle.artifacts[0].locator;
  bundle.artifacts[0].locator = "replacement";
  completed.diagnostics[0].message = "replacement";
  completed.metrics.output_bytes = 0;
  const result = await captureValidated(validated, context.stage, context.signal);
  assert.equal(result.bundle.artifacts[0].locator, locator);
  assert.equal(result.diagnostics[0].message, "No page");
  assert.ok(result.metrics.output_bytes > 0);
  const { captures } = result;
  const first = captures.get(id);
  assert.ok(captures.has(id));
  assert.equal(first.handle, originals[0].handle);
  assert.equal(Object.isFrozen(first.handle), false);
  first.handle[0] = 42;
  assert.equal(originals[0].handle[0], 42);
  originals[0].bytes = -1;
  assert.equal(first.bytes, bundle.artifacts[0].size_bytes);
  for (const mutate of [
    () => result.captures = new Map(),
    () => result.bundle.artifacts[0].locator = "other",
    () => result.bundle.relations[0].page_fragment.page_index++,
    () => result.bundle.entries.pop(),
    () => result.diagnostics[0].message = "other",
    () => result.metrics.input_bytes++,
    () => first.sha256 = "",
    () => first.handle = {},
    () => captures.get = () => null,
    () => captures.set(id, null),
    () => captures.delete(id),
    () => captures.clear(),
    () => Map.prototype.clear.call(captures),
  ]) assert.throws(mutate, TypeError);

  const observed = [];
  captures.forEach(function (value, key, map) {
    assert.equal(this, observed);
    assert.equal(map, captures);
    this.push([key, value]);
  }, observed);
  assert.deepEqual(observed, [...captures]);
  assert.deepEqual([...captures.keys()], bundle.artifacts.map(item => item.artifact_id));
  assert.deepEqual([...captures.values()], observed.map(([, value]) => value));
  const pair = captures.entries().next().value;
  pair[1] = null;
  assert.equal(captures.get(id), first);
});

test("malformed or unexpected results are rejected before opening any files", async () => {
  for (const mutate of [
    ({ context }) => context.server.version = "wrong",
    ({ context }) => context.taskId = "wrong",
    ({ bundle }) => bundle.task_id = "wrong",
    ({ bundle }) => bundle.artifacts.at(-1).locator = "dir/../file",
    ({ bundle }) => bundle.artifacts.at(-1).logical_path = bundle.artifacts[0].logical_path,
    ({ bundle }) => bundle.artifacts.at(-1).suggested_name = "a/b",
    ({ bundle }) => bundle.artifacts.at(-1).size_bytes = -1,
    ({ bundle }) => bundle.artifacts.at(-1).sha256 = "a".repeat(63),
    ({ bundle }) => bundle.entries[0].preferred = false,
    ({ completed }) => completed.metrics.output_bytes = 0.5,
    ({ completed }) => completed.diagnostics = [],
    ({ completed }) => completed.diagnostics.push(completed.diagnostics[0]),
    ({ completed }) => completed.diagnostics[0].artifact_id = "missing",
    ({ context }) => context.plan.output_shape.relation_payloads = [],
    ({ context }) => context.plan.output_shape.relation_types = [],
    ({ context }) => context.plan.output_shape.artifact_kinds = ["document"],
    ({ context }) => context.plan.output_shape.cardinality = "one",
    ({ context }) => context.plan.effective_options.recognize_text = false,
    ({ context }) => context.plan.effective_options.preserve_resources = false,
  ]) {
    const state = scenario(true);
    mutate(state);
    await assert.rejects(capture(state.completed, state.context), err =>
      ["invalid_diagnostic", "invalid_bundle"].includes(err.code), String(mutate));
    assert.deepEqual(state.calls, []);
  }
});

test("each host budget accepts its exact bound and rejects one less", async () => {
  const { bundle, completed, context, calls } = scenario();
  context.limits = {
    artifacts: bundle.artifacts.length, entries: bundle.entries.length, relations: bundle.relations.length,
    artifactBytes: Math.max(...bundle.artifacts.map(a => a.size_bytes)), totalBytes: completed.metrics.output_bytes,
  };
  await capture(completed, context);
  calls.length = 0;
  for (const key of Object.keys(context.limits)) {
    const smaller = { ...context.limits, [key]: context.limits[key] - 1 };
    await assert.rejects(capture(completed, { ...context, limits: smaller }), { code: "bundle_limit" });
    assert.deepEqual(calls, []);
  }
});

test("host changes, duplicate identities or handles, mismatched private copies and late cancellation fail", async () => {
  const handle = {};
  for (const change of [
    copy => copy.identity = "alias",
    copy => copy.handle = handle,
    copy => copy.bytes++,
    copy => copy.sha256 = "0".repeat(64),
    (_, state) => state.context.stage.root = "/other",
    (_, state) => state.controller.abort(),
  ]) {
    const state = scenario();
    const original = state.context.stage.capture;
    state.context.stage.capture = async (...args) => {
      const copy = await original(...args);
      change(copy, state);
      return copy;
    };
    await assert.rejects(capture(state.completed, state.context), err =>
      err.name === "AbortError" || err.code === "invalid_bundle");
    assert.ok(state.calls.length > 0 && state.calls.length <= 2);
  }
});

test("source diagnostics use authenticated Unicode scalar ranges and atomic ordered edits", () => {
  const input = { input_id: "s", sha256: "a".repeat(64), size_bytes: 6 };
  const diagnostic = {
    code: "warning", severity: "warning", message: "Check", evidence_schema: "docwen.machine.diagnostic_evidence.v1",
    source: { input_id: "s", sha256: input.sha256, encoding: "utf-8", coordinate_system: "unicode_code_point",
      offset_base: 0, range_end: "exclusive" },
    range: { start: 0, end: 1 }, related_ranges: [{ start: 1, end: 2 }],
    fixes: [{ fix_id: "a", edits: [
      { range: { start: 0, end: 2 }, replacement: "" }, { range: { start: 3, end: 3 }, replacement: "!" },
    ] }],
  };
  const validate = item => diagnostics([item], [input], new Set(["a"]), () => [..."A😀B"].length);
  assert.deepEqual(validate(diagnostic), [diagnostic]);
  for (const mutate of [
    d => d.range.end = 0, d => d.range.end = 4, d => d.source.sha256 = "b".repeat(64),
    d => d.source.input_id = "other", d => d.artifact_id = "a", d => d.source.extra = true,
    d => d.fixes[0].edits.reverse(), d => d.fixes[0].edits[1].range.start = 1,
    d => d.fixes[0].edits[1].replacement = "😀".repeat(4097),
    d => d.related_ranges = Array(17).fill(d.range),
  ]) {
    const copy = structuredClone(diagnostic);
    mutate(copy);
    assert.throws(() => validate(copy), { code: "invalid_diagnostic" });
  }
});

const docx = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
for (const [id, media, role = "primary", cardinality = "one"] of [
  ["validate.docx", docx], ["convert.markdown.to_docx", docx], ["convert.markdown_source.to_docx", docx],
  ["convert.markdown_bound.to_docx", docx], ["convert.markdown.to_xlsx", xlsx], ["merge.xlsx.tables", xlsx],
  ["analyze.markdown_source.resources", "application/vnd.docwen.markdown-resource-requests+json"],
  ["merge.pdf.documents", "application/pdf"], ["transform.markdown.heading_numbering", "text/markdown"],
  ["validate.markdown", "application/json", "supplementary"], ["merge.images.to_tiff", "image/tiff", "image"],
  ["convert.xlsx.to_csv", "text/csv", "worksheet", "many"],
  ["convert.markdown_tables.to_csv", "text/csv", "supplementary", "many"],
  ["render.pdf.to_png", "image/png", "image", "many"], ["convert.tiff_frames.to_png", "image/png", "image", "many"],
  ["split.pdf.every_page", "application/pdf", "section", "many"],
  ...["docx", "doc", "wps", "rtf", "odt", "xlsx", "html", "enex"].map(source =>
    ["convert." + source + ".to_markdown", "text/markdown", "primary", "many"]),
  ["opaque.optimizer", "text/markdown", "primary", "many"],
]) {
  test(id + " authenticates entry role, preference, order and media before capture", async () => {
    const { context, completed, bundle, calls } = scenario();
    const capability = context.request.capability;
    context.plan.capability_id = capability.capability_id = id;
    if (id === "opaque.optimizer") Object.assign(capability, { operation: "transform", optimization_id: "gongwen" });
    capability.output_media_types = [media];
    const kind = role === "primary" || role === "section" ? "document" : "resource";
    const markdown = cardinality === "many" && role === "primary";
    Object.assign(context.plan.output_shape, {
      cardinality, artifact_kinds: markdown ? ["document", "resource", "fragment"] : [kind],
      relation_types: markdown ? ["fragment_of", "resource_of"] : [],
    });
    bundle.relations = [];
    bundle.artifacts.length = 1;
    const artifact = bundle.artifacts[0];
    Object.assign(artifact, { kind, media_type: media });
    completed.metrics.output_bytes = artifact.size_bytes;
    const entry = bundle.entries[0];
    entry.role = role;
    assert.equal((await capture(completed, context)).captures.size, 1);
    calls.length = 0;
    const original = { ...entry };
    for (const mutation of [
      { role: role === "primary" ? "supplementary" : "primary" },
      { preferred: false }, { ordinal: 23 }, { role: "supplementary", preferred: false, ordinal: 23 },
    ]) {
      Object.assign(entry, original, mutation);
      await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
    }
    Object.assign(entry, original);
    capability.output_media_types = ["application/octet-stream"];
    artifact.media_type = "application/octet-stream";
    await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
    assert.deepEqual(calls, []);
  });
}

test("generic peers may omit preference, while named PDF split requires exactly one preferred entry", async () => {
  const { context, completed, bundle, calls } = scenario();
  const peers = contract("fixtures/valid/artifact-bundle.pdf-split.json");
  assert.ok(validateGraph(peers, limits).entries.every(entry => !entry.preferred));
  context.plan.capability_id = context.request.capability.capability_id = "split.pdf.every_page";
  context.request.capability.output_media_types = ["application/pdf"];
  context.plan.output_shape.artifact_kinds = ["document"];
  context.plan.output_shape.relation_types = [];
  bundle.artifacts.length = 2;
  bundle.relations = [];
  bundle.entries = bundle.artifacts.map((item, ordinal) => {
    item.kind = "document";
    item.media_type = "application/pdf";
    return { artifact_id: item.artifact_id, role: "section", ordinal, preferred: false };
  }).reverse();
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  assert.deepEqual(calls, []);
  bundle.entries[1].preferred = true;
  const result = await capture(completed, context);
  assert.deepEqual(result.bundle.entries.map(e => [e.ordinal, e.preferred]), [[1, false], [0, true]]);
});

test("partition requires both selected and remaining parts and prefers the selection", async () => {
  for (const [count, selected] of [[1, 0], [3, 0], [2, 1], [2, 0]]) {
    const { context, completed, bundle, calls } = scenario();
    context.plan.capability_id = context.request.capability.capability_id = "split.pdf.partition";
    context.request.capability.output_media_types = ["application/pdf"];
    Object.assign(context.plan.output_shape, { artifact_kinds: ["document"], relation_types: [] });
    bundle.artifacts.length = count;
    bundle.relations = [];
    bundle.entries = bundle.artifacts.map((item, ordinal) => {
      Object.assign(item, { kind: "document", media_type: "application/pdf" });
      return { artifact_id: item.artifact_id, role: "section", ordinal, preferred: ordinal === selected };
    }).reverse();
    if (count === 2 && selected === 0) assert.equal((await capture(completed, context)).captures.size, 2);
    else {
      await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
      assert.deepEqual(calls, []);
    }
  }
});

test("a peer cannot authorize page payloads for DOCX", async () => {
  const { context, completed, resource, calls } = markdownScenario("docx");
  context.plan.output_shape.relation_payloads = ["page_resource"];
  resource.page_resource = { source_page: 7 };
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  assert.deepEqual(calls, []);
});

test("DOCX recognition and image OCR cannot invent unauthorized sidecars", async () => {
  const { context, completed, bundle, calls } = scenario();
  bundle.relations = bundle.relations.filter(item => item.type !== "derived_from");
  const resource = bundle.relations.find(item => item.type === "resource_of");
  resource.role = "image";
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  context.plan.capability_id = context.request.capability.capability_id = "convert.docx.to_markdown";
  context.plan.output_shape.relation_types = ["resource_of", "fragment_of"];
  const options = context.plan.effective_options;
  options.ocr_placement = "main_md";
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  options.ocr_placement = "image_md";
  options.preserve_resources = false;
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  assert.deepEqual(calls, []);
  options.preserve_resources = true;
  assert.equal((await capture(completed, context)).captures.size, 3);
});

function markdownScenario(source, { keep = true, recognize = true, mode = "file", placement = "image_md",
  image = true, text = true } = {}) {
  const state = scenario();
  const { context, bundle } = state;
  context.plan.capability_id = context.request.capability.capability_id = `convert.${source}.to_markdown`;
  context.plan.output_shape.relation_types = ["resource_of", "fragment_of"];
  context.plan.effective_options = {
    ...(source === "xlsx" ? { to_md_keep_images: keep, to_md_enable_ocr: recognize } :
      { preserve_resources: keep, recognize_text: recognize }),
    image_mode: mode, ocr_placement: placement,
  };
  bundle.artifacts = bundle.artifacts.filter(item => item.kind === "document" ||
    (item.kind === "resource" ? image : text));
  bundle.relations = bundle.relations.filter(item => (image && item.type === "resource_of") ||
    (text && item.type === "fragment_of"));
  const resource = bundle.relations.find(item => item.type === "resource_of");
  if (resource) Object.assign(resource, { role: "image", ordinal: 0 });
  return { ...state, resource, file: bundle.artifacts.find(item => item.kind === "resource") };
}

for (const source of ["html", "enex", "xlsx"]) {
  test(`${source} image and OCR settings independently constrain sidecars before capture`, async () => {
    for (const settings of [{ keep: false }, { recognize: false }, { placement: "main_md" },
      { mode: "omit" }, { mode: "base64", image: false }, { mode: "base64", text: false }]) {
      const { context, completed, calls } = markdownScenario(source, settings);
      await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
      assert.deepEqual(calls, []);
    }
    for (const settings of [{}, { mode: "embed" }, { keep: false, image: false },
      { mode: "omit", image: false }, { placement: "main_md", text: false }, { recognize: false, text: false }]) {
      const { context, completed, bundle } = markdownScenario(source, settings);
      assert.equal((await capture(completed, context)).captures.size, bundle.artifacts.length);
    }
  });

  test(`${source} validates sidecar owners, roles and media`, async () => {
    const { context, completed, bundle, resource, file, calls } = markdownScenario(source);
    const fragment = bundle.artifacts.find(item => item.kind === "fragment");
    const text = bundle.relations.find(item => item.type === "fragment_of");
    for (const [item, key, value] of [
      [resource, "target_artifact_id", fragment.artifact_id], [resource, "role", "preview"],
      [resource, "role", "original"], [text, "role", "section"],
      [fragment, "media_type", "text/plain"], [file, "media_type", "application/pdf"],
    ]) {
      const previous = item[key];
      item[key] = value;
      await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
      item[key] = previous;
    }
    resource.role = "original";
    file.media_type = "application/pdf";
    if (source === "xlsx") await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
    assert.deepEqual(calls, []);
  });
}

for (const format of ["html", "enex"]) test(format + " keeps original non-image attachments when authorized", async () => {
  for (const mode of ["file", "omit", "base64"]) {
    const { context, completed, resource, file, calls } = markdownScenario(format, { mode, text: false, keep: false });
    resource.role = "original";
    file.media_type = "application/pdf";
    await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
    assert.deepEqual(calls, []);
    context.plan.effective_options.preserve_resources = true;
    assert.equal((await capture(completed, context)).captures.size, 2);
  }
});

function gongwenScenario({ attachment = true, image = true, keep = true, mode = "file" } = {}) {
  const state = markdownScenario("docx", { recognize: false, keep, mode, image, text: attachment });
  const { context, bundle, resource } = state;
  const capability = context.request.capability;
  Object.assign(capability, { operation: "transform", optimization_id: "gongwen" });
  context.plan.capability_id = capability.capability_id = "opaque.optimizer";
  delete context.plan.effective_options.ocr_placement;
  context.plan.output_shape.relation_types.push("attachment_of");
  const document = bundle.artifacts.find(item => item.kind === "fragment");
  if (document) {
    document.kind = "document";
    Object.assign(bundle.relations.find(item => item.type === "fragment_of"),
      { type: "attachment_of", role: "attachment" });
    if (resource) resource.target_artifact_id = document.artifact_id;
    bundle.relations.reverse();
  }
  return { ...state, document };
}

test("Gongwen accepts Markdown attachments without images and images owned by either document", async () => {
  for (const settings of [{ image: false, keep: false }, { attachment: false }, { mode: "embed" }]) {
    const { context, completed, bundle, file } = gongwenScenario(settings);
    if (settings.mode === "embed") file.media_type = "application/octet-stream";
    assert.equal((await capture(completed, context)).captures.size, bundle.artifacts.length);
  }
});

test("Gongwen rejects unauthorized extracted images, sidecar OCR and invalid attachment media before capture", async () => {
  for (const settings of [{ keep: false, attachment: false }, { keep: false }, { mode: "omit" }, { mode: "base64" }]) {
    const { context, completed, calls } = gongwenScenario(settings);
    await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
    assert.deepEqual(calls, []);
  }
  const { context, completed, calls, document, resource, file, bundle } = gongwenScenario();
  for (const [item, key, value] of [
    [document, "media_type", "text/plain"], [resource, "role", "original"], [file, "media_type", "application/pdf"],
  ]) {
    const previous = item[key];
    item[key] = value;
    await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
    item[key] = previous;
  }
  document.kind = "fragment";
  Object.assign(bundle.relations.find(item => item.type === "attachment_of"), { type: "fragment_of", role: "ocr_text" });
  resource.target_artifact_id = bundle.entries[0].artifact_id;
  for (const recognize of [false, true]) {
    context.plan.effective_options.recognize_text = recognize;
    await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  }
  assert.deepEqual(calls, []);
});

test("Gongwen attachments must belong directly to the primary document", async () => {
  const { context, completed, calls, bundle, file, resource } = gongwenScenario();
  Object.assign(file, { kind: "document", media_type: "text/markdown" });
  Object.assign(resource, { type: "attachment_of", role: "attachment" });
  await assert.rejects(capture(completed, context), { code: "invalid_bundle" });
  assert.deepEqual(calls, []);
});

test("verified source lengths are required before accepting diagnostic evidence", async () => {
  const { context, completed, calls } = scenario();
  const input = { input_id: "article", sha256: "b".repeat(64), size_bytes: 5 };
  context.request.inputs = [input];
  completed.diagnostics.push({
    severity: "info", code: "example", message: "Example",
    evidence_schema: "docwen.machine.diagnostic_evidence.v1",
    source: { input_id: input.input_id, sha256: input.sha256, encoding: "utf-8",
      coordinate_system: "unicode_code_point", offset_base: 0, range_end: "exclusive" },
    range: { start: 0, end: 3 },
  });
  await assert.rejects(capture(completed, context), { code: "invalid_diagnostic" });
  context.sourceLength = () => 2;
  await assert.rejects(capture(completed, context), { code: "invalid_diagnostic" });
  assert.deepEqual(calls, []);
  completed.diagnostics[0].range.end = 2;
  assert.equal((await capture(completed, context)).diagnostics.length, 1);
});

test("completed bundles require source evidence for reserved Markdown diagnostics", () => {
  const { completed, context } = scenario();
  completed.diagnostics = [{ severity: "warning", code: "docwen.diagnostic", message: "check" }];
  validateCompleted(completed, context);
  for (const suffix of ["image.reference_missing", "anchor.dangling", "unknown"]) {
    completed.diagnostics[0].code = "docwen.markdown." + suffix;
    assert.throws(() => validateCompleted(completed, context), { code: "invalid_diagnostic" });
  }
});
