import assert from "node:assert/strict";
import { randomUUID } from "node:crypto";
import { cp, mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";

const [consumer, fixtureDir, evidence] = process.argv.slice(2).map(value => path.resolve(value));
const tarball = process.env.DOCWEN_DSH_TEST_PACKAGE;
assert.ok(consumer && fixtureDir && evidence && tarball);
const { withInstalledHost } = await import(pathToFileURL(path.join(consumer, "scripts/host-smoke.mjs")));
const overlay = await mkdtemp(path.join(os.tmpdir(), "docwen-dsh-test-fixture-"));
const fixturePath = "test/fixtures/session-history";
const patchedIndex = path.join(overlay, fixturePath, "index.mjs");

const fixture = file => readFile(path.join(fixtureDir, file));
const save = (file, payload) => writeFile(path.join(evidence, file), payload, { flag: "wx" });

async function checked(response) {
  assert.ok(response.ok, `Harness returned ${response.status}: ${response.ok ? "" : await response.text()}`);
  return response;
}

try {
  await mkdir(path.dirname(path.join(overlay, fixturePath)), { recursive: true });
  await cp(path.join(consumer, fixturePath), path.join(overlay, fixturePath), { recursive: true });
  let seed = await readFile(patchedIndex, "utf8");
  // This overlay contains only the separate, synthetic Harness history seeder.
  // Keep all its stock routes and assertions. Supply two additional authored reply sections.
  for (const [part, turn] of [["first", 1], ["second", 2]]) {
    const marker = `appendReply(combined, ${turn}, ${part},`;
    assert.equal(seed.split(marker).length, 2, `Missing unique fixture marker: ${marker}`);
    const addition = (await fixture(`${part}-reply.md`)).toString().trimEnd();
    const replacement = turn === 1
      ? `appendReply(combined, ${turn}, ${part}.replace('~~~text', ${JSON.stringify(addition + "\n\n~~~text")}),`
      : `appendReply(combined, ${turn}, ${part} + ${JSON.stringify("\n\n" + addition)},`;
    seed = seed.replace(marker, replacement);
  }
  await writeFile(patchedIndex, seed);

  await withInstalledHost({ packageDir: overlay, tarball }, async ({ request, rpc, uri, workspace, catalog, sessionId }) => {
    const png = await fixture("probe.png");
    await writeFile(path.join(workspace, "probe.png"), png, { flag: "wx" });
    async function processRequest(capabilityId, source, options) {
      return request(uri("run"), {
        method: "POST", headers: { "content-type": "application/json" },
        body: JSON.stringify({ action: "process", capabilityId, sources: [source], options }),
      });
    }

    async function exportWorkspaceCase(name) {
      const filename = `${name}.md`;
      await writeFile(path.join(workspace, filename), await fixture(filename), { flag: "wx" });
      return processRequest("convert.markdown_source.to_docx", { kind: "workspace", path: filename });
    }

    async function resultFile(result, artifactId = result.primary) {
      const response = await checked(await request(uri("file", { resultId: result.id, artifactId })));
      return Buffer.from(await response.arrayBuffer());
    }

    const resultSource = result => ({ kind: "result", resultId: result.id, artifactId: result.primary });

    const linked = await (await checked(await exportWorkspaceCase("linked"))).json();
    const linkedFile = await checked(await request(uri("file", { resultId: linked.id })));
    await save("linked.docx", Buffer.from(await linkedFile.arrayBuffer()));

    const inline = await exportWorkspaceCase("inline");
    assert.equal(inline.status, 422, "Frozen DSH rejects inline raster before handing off to Core");
    const inlineProblem = await inline.json();
    assert.equal(inlineProblem.code, "linked_image_unavailable");

    const combinedSessionId = "combined-" + randomUUID();
    assert.notEqual(combinedSessionId, sessionId);
    await rpc("session/create", { request: { sessionId: combinedSessionId, cwd: workspace } });
    const query = new URLSearchParams({ combinedSessionId });
    const { messageIds } = await (await checked(await request(`/api/docwen-smoke-seed?${query}`, { method: "POST" }))).json();
    const template = catalog.templates.find(item => item.target === "docx" && item.is_default)
      ?? catalog.templates.find(item => item.target === "docx");
    assert.ok(template);
    const combined = await (await checked(await request(uri("run", { sessionId: combinedSessionId }), {
      method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({
        action: "export", messageIds,
        options: { template_name: template.id, markdown_extensions: { input: { typed_endnotes: true, extended_headings: true } } },
      }),
    }))).json();
    const word = await checked(await request(uri("file", { sessionId: combinedSessionId, resultId: combined.id })));
    await save("navigation.docx", Buffer.from(await word.arrayBuffer()));
    await save("boundary.json", JSON.stringify({ inlineRaster: { status: inline.status, issue: inlineProblem.code } }, null, 2));

    const initial = await (await checked(await exportWorkspaceCase("escaped-alt"))).json();
    await save("escaped-alt-initial.docx", await resultFile(initial));
    const markdown = await (await checked(await processRequest("convert.docx.to_markdown", resultSource(initial), {
      preserve_resources: true, image_mode: "file", image_link_style: "markdown_embed", recognize_text: false,
    }))).json();
    const markdownBytes = await resultFile(markdown);
    await save("escaped-alt-export.md", markdownBytes);
    assert.ok(markdownBytes.toString("utf8").includes("![Total \\] March]("),
      "Core must escape an authored closing bracket in the separate-file image description");
    const images = markdown.files.filter(file => file.media === "image/png");
    assert.equal(images.length, 1, "The import must return a single separate PNG");
    const exportedImage = await resultFile(markdown, images[0].id);
    await save("escaped-alt-export.png", exportedImage);
    assert.deepEqual(exportedImage, png, "The import must preserve the separate raster bytes");
    const restored = await (await checked(await processRequest("convert.markdown_source.to_docx", resultSource(markdown)))).json();
    await save("escaped-alt-restored.docx", await resultFile(restored));
  });
} finally {
  await rm(overlay, { recursive: true, force: true });
}
