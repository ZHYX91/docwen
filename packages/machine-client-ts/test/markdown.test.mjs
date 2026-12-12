import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import test from "node:test";
import {
  buildMarkdownBindings, MarkdownError, MARKDOWN_ANALYSIS_LIMIT_BYTES, parseMarkdownAnalysis,
} from "../dist/markdown.js";
import { sourceSegments, verifyText } from "../dist/text.js";

const fixture = name => readFileSync(new URL("../../../contracts/fixtures/valid/" + name + ".json", import.meta.url));
const raw = fixture("markdown-resource-requests");
const expected = JSON.parse(fixture("markdown-resource-bindings"));
const authored = "😀e\u0301\r\n![图](a.png)";
const sha256 = input => createHash("sha256").update(input).digest("hex");
const verify = text => verifyText({
  input_id: "source", size_bytes: Buffer.byteLength(text), sha256: sha256(text),
}, text, { maxBytes: 1024 * 1024, sha256 });
const image = {
  input_id: "image", kind: "resource", role: "linked_resource", media_type: "image/png",
  logical_path: "img.png", locator: { kind: "local_path", path: "/private/img.png" },
  size_bytes: 3, sha256: "e".repeat(64),
};
const serialize = value => Buffer.from(JSON.stringify(value));
const span = (start, end) => ({ start, end });

async function example(texts = [authored]) {
  const source = await verify(texts.join("\n\n"));
  const parts = await Promise.all(texts.map(verify));
  const report = JSON.parse(raw);
  report.source.sha256 = source.sha256;
  report.source_segments = sourceSegments(source, parts);
  const options = {
    source_segments: report.source_segments, template_name: report.consumption.template_id,
    markdown_extensions: structuredClone(report.markdown_extensions),
  };
  const parse = (data = serialize(report), extra = {}) =>
    parseMarkdownAnalysis(data, source, options, { sha256, parts, ...extra });
  return { report, options, parse };
}

test("Python canonical bytes, scalar offsets and bindings match exactly; callers cannot forge snapshots", async () => {
  const { parse } = await example();
  const buffer = Buffer.from(raw);
  const pending = parse(buffer, { sha256: async bytes => { await Promise.resolve(); return sha256(bytes); } });
  buffer.fill(0);
  const result = await pending;
  assert.equal(result.analysis_sha256, "aca049e007f8fd13229a72af5455c029a9eb45f5b8aa454d2aa900e062bd1f7d");
  assert.ok(Object.isFrozen(result.requests[0].range));
  const bindings = buildMarkdownBindings(result, expected.items, [image]);
  assert.deepEqual(bindings, expected);
  assert.ok(Object.isFrozen(bindings.items[0]));
  assert.throws(() => buildMarkdownBindings({ ...result }, expected.items, [image]), MarkdownError);
  const spaced = Buffer.concat([raw, Buffer.from("\n")]);
  assert.equal((await parse(spaced)).analysis_sha256, sha256(spaced));
});

test("closed JSON, template, effective dialect, source, coordinates and hashes", async () => {
  const { report, parse } = await example();
  for (const bad of [
    Buffer.from([255]), Buffer.concat([Buffer.from("\ufeff"), raw]),
    Buffer.from(raw.toString().replace('"requests":', '"requests":[],"requests":')),
    Buffer.alloc(MARKDOWN_ANALYSIS_LIMIT_BYTES + 1),
  ]) await assert.rejects(parse(bad), MarkdownError);
  for (const mutate of [
    x => x.extra = 1, x => x.grammar += "x", x => x.source.offset_base = false,
    x => x.source.sha256 = "0".repeat(64), x => x.source_segments[0].range.start = 1,
    x => x.consumption.template_id = "template.docx." + "e".repeat(64),
    x => x.consumption.policy_sha256 = "A".repeat(64), x => x.markdown_extensions.input.typed_endnotes = true,
    x => x.requests[0].range.start++, x => x.requests[0].target_range.end++,
    x => x.requests[0].target = "other.png", x => x.requests[0].definition_range = span(0, 1),
    x => x.requests[0].token_sha256 = "1".repeat(64), x => x.requests[0].id = "r2",
    x => x.requests[0].kind = "wiki_embed", x => x.requests[0].extra = true,
    x => x.requests.push({ ...x.requests[0], id: "r2" }),
  ]) {
    const copy = structuredClone(report);
    mutate(copy);
    await assert.rejects(parse(serialize(copy)), MarkdownError);
  }
});

test("separate occurrences share a definition, cannot borrow another note's definition", async () => {
  const text = "![甲][p] ![甲][p]\n\n[p]: img.png";
  const { report, parse } = await example(["\ufeff😀", text, text]);
  report.requests = [0, 8].map((start, i) => ({
    id: "r" + (i + 1), segment_id: "s2", kind: "image", syntax: "full",
    token_sha256: sha256("![甲][p]"), range: span(start + 4, start + 11),
    definition_range: span(21, 33), target: "img.png", target_range: span(26, 33),
  }));
  const analysis = await parse();
  const items = report.requests.map(({ id }) => ({ id, input_id: "image" }));
  assert.deepEqual(buildMarkdownBindings(analysis, items, [image]).items, items);
  assert.throws(() => buildMarkdownBindings(analysis, items.toReversed(), [image]), MarkdownError);
  const second = { ...image, input_id: "second", logical_path: "other.png" };
  items[1].input_id = "second";
  assert.deepEqual(buildMarkdownBindings(analysis, items, [image, second]).items, items);
  await assert.rejects(parse(undefined, { parts: undefined }), MarkdownError);
  report.requests[1].definition_range = span(52, 64);
  report.requests[1].target_range = span(57, 64);
  await assert.rejects(parse(), MarkdownError);
});

test("typed binding alternatives and actual linked handle coverage", async () => {
  const analysis = await (await example()).parse();
  for (const handles of [[], [image, image], [{ ...image, media_type: "image/svg+xml" }],
    [{ ...image, role: "source" }], [image, { ...image, input_id: "unused", logical_path: "x.png" }]]) {
    assert.throws(() => buildMarkdownBindings(analysis, expected.items, handles), MarkdownError);
  }
  for (const items of [[], [{ id: "r1", status: "literal" }], [{ id: "r1", href: "https://example.com" }],
    [{ id: "r1", input_id: "image", more: false }]]) {
    assert.throws(() => buildMarkdownBindings(analysis, items, [image]), MarkdownError);
  }
});

test("escaped bang navigation, note-only literal and safe links", async () => {
  const { report, parse } = await example(["\\![[Note]] ![[Page]]"]);
  report.requests = [
    { id: "r1", segment_id: "s1", kind: "wiki_navigation", syntax: "wiki", token_sha256: sha256("[[Note]]"),
      range: span(2, 10), target_range: span(4, 8), target: "Note" },
    { id: "r2", segment_id: "s1", kind: "wiki_embed", syntax: "wiki", token_sha256: sha256("![[Page]]"),
      range: span(11, 20), target_range: span(14, 18), target: "Page" },
  ];
  const analysis = await parse();
  const bind = href => buildMarkdownBindings(analysis, [{ id: "r1", href }, { id: "r2", status: "literal" }], []);
  for (const url of ["obsidian://open?file=dir%2Fnote%23part&vault=example", "https://example.com:80/path",
    "https://[::1]/", "http://[2001:db8::1]:443/test", "https://[::ffff:192.0.2.1]/",
    "mailto:test@example.com"]) assert.equal(bind(url).items[0].href, url);
  for (const url of ["obsidian://open?vault=a&file=..%2Fx", "obsidian://open?vault=a&file=%2Fabs",
    "obsidian://open?vault=a&file=x&cmd=y", "obsidian://open?vault=a&file=C%3A%2Fx", "file:///x",
    "https://[abc]/", "https://[12345::1]/", "https://[1::2::3]/", "https://[::ffff:192.0.2.256]/",
    "https://user@example.com", "https://x:65536", "https://x/%FF", "https://x/%00",
    "https://x/" + "😀".repeat(4096)]) assert.throws(() => bind(url), MarkdownError);
});

test("empty sources and cancellation during hashing", async () => {
  const { parse, report } = await example([""]);
  report.requests = [];
  assert.deepEqual(buildMarkdownBindings(await parse(), [], []).items, []);
  const controller = new AbortController();
  await assert.rejects(parse(undefined, {
    signal: controller.signal, sha256(bytes) { controller.abort(); return sha256(bytes); },
  }), { name: "AbortError" });
});

test("paired multi-segment Python requests and negative conformance vectors", async () => {
  const invalid = name => readFileSync(new URL("../../../contracts/fixtures/invalid/markdown-resource-" + name + ".json", import.meta.url));
  const multi = await example(["![x][pic]\r\n[pic]: a.png", "[[笔记]] ![[Note]]"]);
  const bytes = fixture("markdown-resource-requests.segments");
  multi.options.markdown_extensions = JSON.parse(bytes).markdown_extensions;
  const analysis = await multi.parse(bytes);
  const bindings = JSON.parse(fixture("markdown-resource-bindings.segments"));
  assert.deepEqual(buildMarkdownBindings(analysis, bindings.items, [image]), bindings);
  await assert.rejects(multi.parse(invalid("requests.cross-segment")), MarkdownError);

  const { parse } = await example();
  for (const name of ["bad-definition", "bad-unknown", "bad-wiki", "token-digest"]) {
    await assert.rejects(parse(invalid("requests." + name)), MarkdownError);
  }
  const single = await parse();
  for (const name of ["bad-mixed", "wrong-kind"]) {
    assert.throws(() => buildMarkdownBindings(single, JSON.parse(invalid("bindings." + name)).items, [image]), MarkdownError);
  }
  const stale = JSON.parse(invalid("bindings.stale"));
  assert.notEqual(buildMarkdownBindings(single, stale.items, [image]).analysis_sha256, stale.analysis_sha256);
});

test("binding limit counts UTF-8 bytes rather than code units", async () => {
  const count = 350;
  const { report, parse } = await example(["[[X]]".repeat(count)]);
  const hash = sha256("[[X]]");
  report.requests = Array.from({ length: count }, (_, i) => ({
    id: "r" + (i + 1), segment_id: "s1", kind: "wiki_navigation", syntax: "wiki",
    token_sha256: hash, range: span(i * 5, i * 5 + 5), target_range: span(i * 5 + 2, i * 5 + 3), target: "X",
  }));
  const analysis = await parse();
  const href = "https://example.org/" + "字".repeat(4040);
  assert.throws(() => buildMarkdownBindings(analysis, analysis.requests.map(({ id }) => ({ id, href })), []),
    { code: "markdown_bindings_limit" });
});

test("a definition cannot cover another request even if every digest matches", async () => {
  const { report, parse } = await example(["![A][p] ![B](img.png)\n\n[p]: img.png"]);
  report.requests = [
    { id: "r1", segment_id: "s1", kind: "image", syntax: "full", token_sha256: sha256("![A][p]"),
      range: span(0, 7), definition_range: span(23, 35), target: "img.png", target_range: span(28, 35) },
    { id: "r2", segment_id: "s1", kind: "image", syntax: "inline", token_sha256: sha256("![B](img.png)"),
      range: span(8, 21), target: "img.png", target_range: span(13, 20) },
  ];
  await parse();
  report.requests[0].definition_range = span(8, 35);
  await assert.rejects(parse(), MarkdownError);
});

for (const [prefix, name, kind] of [
  ["![[", "pic.png", "image"], ["[[", "Note", "wiki_navigation"], ["![[", "A B", "wiki_embed"],
  ["[[", "\ufeffnote", "wiki_navigation"],
]) {
  test("Wiki target excludes exactly the Core whitespace around " + kind, async () => {
    for (const [before, after, alias] of [
      [" ", " ", ""], ["\u0085", "", ""], ["", "\u0085", "|alias"],
      ["\u001c\u001d", "\u001e\u001f", "\\|alias"], ["\u2003", "\u00a0", ""],
    ]) {
      const mark = prefix + before + name + after + alias + "]]";
      const { report, parse } = await example([mark]);
      const start = prefix.length + before.length;
      const end = start + name.length;
      const item = {
        id: "r1", segment_id: "s1", kind, syntax: "wiki",
        token_sha256: sha256(mark), range: span(0, mark.length),
      };
      for (const [left, right] of [[start, end], [start - 1, end], [start, end + 1], [start + 1, end]]) {
        const target = mark.slice(left, right);
        report.requests = [{ ...item, target, target_range: span(left, right) }];
        if (left === start && right === end) assert.equal((await parse()).requests[0].target, name);
        else await assert.rejects(parse(), MarkdownError);
      }
    }
  });
}

test("literal percentages in Wiki names survive analysis unchanged", async () => {
  for (const target of ["Progress 100%", "翻译稿 60%", "100%.png", "A%20B.png", "%2Fabsolute", "https%3Ahost"]) {
    const image = target.endsWith(".png");
    const prefix = image ? "![[" : "[[";
    const mark = prefix + target + "]]";
    const { report, parse } = await example([mark]);
    report.requests = [{
      id: "r1", segment_id: "s1", kind: image ? "image" : "wiki_navigation", syntax: "wiki",
      token_sha256: sha256(mark), range: span(0, mark.length),
      target_range: span(prefix.length, mark.length - 2), target,
    }];
    if (target === "%2Fabsolute" || target === "https%3Ahost") await assert.rejects(parse(), MarkdownError);
    else assert.equal((await parse()).requests[0].target, target);
  }
});

for (const [mark, definition, target, valid] of [
  ["![x](a.png 'b.png')", "", "b.png", false],
  ["![x](dir/a.png)", "", "a.png", false],
  ["![x](dir/a.png)", "", "dir/a", false],
  ["![x][a]", "[a]: dir/a.png", "a.png", false],
  ["![x][a]", "[a]: img.png 'other.png'", "other.png", false],
  ["![x]( <dir/a.png> 'title')", "", "dir/a.png", true],
  ["![x][a]", "> [a]:\r\n> <dir/a.png> 'title'", "dir/a.png", true],
  ["![`[\\]`](a.png)", "", "a.png", true],
  ["![`[\\]`][a]", "[a]: a.png", "a.png", true],
  ["![``[a`\\]``](a.png)", "", "a.png", true],
  ["![``[\\]`](a.png)", "", "a.png", true],
  ["![\\`[\\]`](a.png)", "", "a.png", false],
  ["![`[\\\\]`](a.png)", "", "a.png", true],
  ["![`\\]`](a.png)", "", "a.png", false],
  ["![`\\[`](a.png)", "", "a.png", false],
  ["![`unclosed \\]](a.png)", "", "a.png", true],
  ["![x][a]", "[a]: a.png\f'title'", "a.png", true],
  ["![x][a]", "[a]: <a.png>\f(title)", "a.png", true],
  ["![x][a]", "[a]: a.png\v'title'", "a.png", false],
  ["![x](a.png\f'title')", "", "a.png", false],
  ["![x](<a.png>\f'title')", "", "a.png", false],
]) {
  test("image destination boundaries: " + mark + definition + " -> " + target, async () => {
    const text = mark + (definition ? "\n\n" + definition : "");
    const { report, parse } = await example([text]);
    const offset = text.lastIndexOf(target);
    report.requests = [{
      id: "r1", segment_id: "s1", kind: "image", syntax: definition ? "full" : "inline",
      token_sha256: sha256(mark), range: span(0, mark.length), target, target_range: span(offset, offset + target.length),
      ...(definition && { definition_range: span(mark.length + 2, text.length) }),
    }];
    if (valid) assert.equal((await parse()).requests[0].target, target);
    else await assert.rejects(parse(), MarkdownError);
  });
}

for (const quote of ["> ", "> > "]) {
  for (const newline of ["\n", "\r\n"]) {
    test("continued inline destination retains block quote offsets " + JSON.stringify([quote, newline]), async () => {
      const target = "a.png";
      const mark = "![a](" + newline + quote + (newline.length === 1 ? target : "<a.png>") + ")";
      const text = quote + mark;
      const { report, parse } = await example([text]);
      const start = text.indexOf(target);
      report.requests = [{
        id: "r1", segment_id: "s1", kind: "image", syntax: "inline",
        token_sha256: sha256(mark), range: span(quote.length, text.length),
        target_range: span(start, start + target.length), target,
      }];
      assert.equal((await parse()).requests[0].target, target);
    });
  }
}

test("Wiki image extensions use lowercase rather than Unicode case folding", async () => {
  const target = "Teſt.ſvg";
  const mark = "![[" + target + "]]";
  const { report, parse } = await example([mark]);
  report.requests = [{
    id: "r1", segment_id: "s1", kind: "wiki_embed", syntax: "wiki", token_sha256: sha256(mark),
    range: span(0, mark.length), target_range: span(3, mark.length - 2), target,
  }];
  assert.equal((await parse()).requests[0].kind, "wiki_embed");
});

for (const [literal, quoted] of [
  ["甲.png", "%E7%94%B2.png"], ["A One.png", "A%20One.png"],
  ["😀%20.png", "%F0%9F%98%80%20.png"], ["O'Brien&Co.png", "O%27Brien&Co.png"],
]) {
  for (const reference of [false, true]) {
    test("literal destination agrees with Core URI quoting " + literal + (reference ? " reference" : " inline"), async () => {
      const mark = reference ? "![x][a]" : "![x](<" + literal + ">)";
      const text = reference ? mark + "\n\n[a]: <" + literal + ">" : mark;
      const { report, parse } = await example([text]);
      const offset = text.indexOf(literal);
      report.requests = [{
        id: "r1", segment_id: "s1", kind: "image", syntax: reference ? "full" : "inline",
        token_sha256: sha256(mark), range: span(0, [...mark].length), target: quoted,
        target_range: span(offset, offset + [...literal].length),
        ...(reference && { definition_range: span(mark.length + 2, [...text].length) }),
      }];
      assert.equal((await parse()).requests[0].target, quoted);
      report.requests[0].target = "other.png";
      await assert.rejects(parse(), MarkdownError);
    });
  }
}

for (const [prefix, name, label] of [["![[", "photo.png", "|300"], ["![[", "photo.png", "\\|300"], ["[[", "Note", "|Alias"]]) {
  test("wiki target ends before the label in " + prefix + name + label + "]]", async () => {
    const mark = prefix + name + label + "]]";
    const { report, parse } = await example([mark]);
    const item = {
      id: "r1", segment_id: "s1", kind: prefix === "[[" ? "wiki_navigation" : "image", syntax: "wiki",
      token_sha256: sha256(mark), range: span(0, mark.length),
      target_range: span(prefix.length, prefix.length + name.length), target: name,
    };
    report.requests = [item];
    assert.equal((await parse()).requests[0].target, name);
    if (item.kind === "image") item.kind = "wiki_embed";
    for (const suffix of label.startsWith("\\") ? ["\\", label] : [label]) {
      item.target = name + suffix;
      item.target_range.end = prefix.length + item.target.length;
      await assert.rejects(parse(), MarkdownError);
    }
  });
}

test("a title cannot supply an inline image destination", async () => {
  const mark = '![x [text] \\]](a.png "caption ](b.png details")';
  const { report, parse } = await example([mark]);
  for (const target of ["a.png", "b.png"]) {
    const offset = mark.indexOf(target);
    report.requests = [{
      id: "r1", segment_id: "s1", kind: "image", syntax: "inline", token_sha256: sha256(mark),
      range: span(0, mark.length), target_range: span(offset, offset + target.length), target,
    }];
    if (target === "a.png") await parse();
    else await assert.rejects(parse(), MarkdownError);
  }
});

for (const [syntax, mark] of [["full", "![x][Some  P]"], ["shortcut", "![Some P]"], ["collapsed", "![Some P][]"]]) {
  test(syntax + " reference must match the claimed definition label", async () => {
    const text = mark + "\n\n[some p]: a.png\n[q]: b.png";
    const { report, parse } = await example([text]);
    for (const target of ["a.png", "b.png"]) {
      const offset = text.indexOf(target);
      report.requests = [{
        id: "r1", segment_id: "s1", kind: "image", syntax, token_sha256: sha256(mark),
        range: span(0, mark.length), target_range: span(offset, offset + target.length), target,
        definition_range: span(text.lastIndexOf("[", offset), offset + target.length),
      }];
      if (target === "a.png") await parse();
      else await assert.rejects(parse(), MarkdownError);
    }
  });
}

for (const eol of ["\n", "\r\n"]) {
  test("reference labels inherit lazy quote containers " + JSON.stringify(eol), async () => {
    // Core reference_image_source strips physical container prefixes, not literal > characters.
    for (const [intro, body, label, syntax, extended = false] of [
      ["\ufeff> ", "a\n> b", "a b", "full"],
      ["one\n\ufeff> ", "a\n    > b", "a > b", "full"],
      ["one\n2. > ", "a\n    > b", "a > b", "full"],
      ["one\n02) > ", "a\n    > b", "a > b", "full"],
      ["one\n01. > ", "a\n    > b", "a b", "full"],
      ["one\n1.\n2. > ", "a\n    > b", "a > b", "full"],
      ["one\n \t\n2. > ", "a\n    > b", "a b", "full"],
      ["one\n===\n2. > ", "a\n    > b", "a b", "full"],
      ["one\n***\n2. > ", "a\n    > b", "a b", "full"],
      ["one\n####### h\n2. > ", "a\n    > b", "a > b", "full"],
      ["one\n####### h\n2. > ", "a\n    > b", "a b", "full", true],
      ["- one\n2. > ", "a\n    > b", "a b", "full"],
      ["> one\n> 2. > ", "a\n>     > b", "a > b", "full"],
      ["a | b\n--- | ---\nx | y\n2. > ", "a\n    > b", "a b", "full"],
      ["> a\n", "a\n> b", "a b", "full"],
      ["> a\n", "a\n> b", "a b", "shortcut"],
      ["> a\n", "a\n> b", "a b", "collapsed"],
      ["> a\nx\ny\n", "a\nb\n> c", "a b c", "full"],
      ["> > start\n> ", "a\n> > b", "a b", "full"],
      ["- > a\n", "a\n  > b", "a b", "full"],
      ["> - a\n", "a\n>   b", "a b", "full"],
      ["> - > a\n", "a\n>   > b", "a b", "full"],
      ["- item\n  - inner\n\n    > a\n", "a\n    > b", "a b", "full"],
      ["> a\n", "a\n    > b", "a > b", "full"],
      ["> a\n", "a\n>     > b", "a > b", "full"],
    ]) {
      const prefix = intro.replaceAll("\n", eol);
      const mark = ((syntax === "full" ? "![p][" : "![") + body + "]" + (syntax === "collapsed" ? "[]" : ""))
        .replaceAll("\n", eol);
      for (const candidate of [label, label === "a > b" ? "a b" : "a > b"]) {
        const definition = "[" + candidate + "]: a.png";
        const text = prefix + mark + eol + eol + definition;
        const { report, options, parse } = await example([text]);
        options.markdown_extensions.input.extended_headings = extended;
        report.markdown_extensions.input.extended_headings = extended;
        report.requests = [{
          id: "r1", segment_id: "s1", kind: "image", syntax, token_sha256: sha256(mark),
          range: span(prefix.length, prefix.length + mark.length), target_range: span(text.length - 5, text.length),
          target: "a.png", definition_range: span(text.length - definition.length, text.length),
        }];
        if (candidate === label) assert.equal((await parse()).requests[0].target, "a.png");
        else await assert.rejects(parse(), MarkdownError);
      }
    }
  });
}

test("quote context restarts per segment without changing scalar offsets", async () => {
  const first = "![p][a\n> b]", second = "![p][a\n    > b]";
  const { report, parse } = await example(["😀", "> a\n" + first + "\n\n[a b]: a.png", second + "\n\n[a > b]: b.png"]);
  report.requests = [
    { id: "r1", segment_id: "s2", kind: "image", syntax: "full", token_sha256: sha256(first),
      range: span(7, 18), target_range: span(27, 32), target: "a.png", definition_range: span(20, 32) },
    { id: "r2", segment_id: "s3", kind: "image", syntax: "full", token_sha256: sha256(second),
      range: span(34, 49), target_range: span(60, 65), target: "b.png", definition_range: span(51, 65) },
  ];
  assert.deepEqual((await parse()).requests.map(item => item.target), ["a.png", "b.png"]);
});

test("a BOM in a later segment contributes to offsets but not quote syntax", async () => {
  const mark = "![x][a\n> b]";
  const { report, parse } = await example(["😀first", "\ufeff> " + mark + "\n\n[a b]: a.png"]);
  report.requests = [{
    id: "r1", segment_id: "s2", kind: "image", syntax: "full", token_sha256: sha256(mark),
    range: span(11, 22), target_range: span(31, 36), target: "a.png", definition_range: span(24, 36),
  }];
  assert.equal((await parse()).requests[0].target, "a.png");
});

test("a shared definition compares escaped brackets and quoted continuation lines", async () => {
  const mark = "![x][A\\] B]";
  const definition = "> [a\\]\r\n> b]: <pic.png>";
  const text = mark + " " + mark + "\n\n" + definition;
  const { report, parse } = await example([text]);
  const offset = text.indexOf("pic.png");
  report.requests = [0, mark.length + 1].map((start, index) => ({
    id: "r" + (index + 1), segment_id: "s1", kind: "image", syntax: "full", token_sha256: sha256(mark),
    range: span(start, start + mark.length), target_range: span(offset, offset + 7), target: "pic.png",
    definition_range: span(text.indexOf(definition), text.length),
  }));
  assert.equal((await parse()).requests.length, 2);
});

for (const container of ["- ", "1. ", "> - ", "- > ", "  12) + > ", "not a list ", "1234567890. "]) {
  test("reference definition container " + JSON.stringify(container), async () => {
    const mark = "![x][p]";
    const text = mark + "\n\n" + container + "[p]: img.png";
    const { report, parse } = await example([text]);
    report.requests = [{
      id: "r1", segment_id: "s1", kind: "image", syntax: "full", token_sha256: sha256(mark),
      range: span(0, mark.length), target_range: span(text.indexOf("img.png"), text.length), target: "img.png",
      definition_range: span(mark.length + 2, text.length),
    }];
    if (["not a list ", "1234567890. "].includes(container)) await assert.rejects(parse(), MarkdownError);
    else assert.equal((await parse()).requests[0].target, "img.png");
  });
}

for (const [opening, next, label] of [["", "> p", "a > p"], ["> ", "> >x", "a >x"], ["> > ", "> > >x", "a >x"]]) {
  test("reference continuation preserves literal > after " + JSON.stringify(opening), async () => {
    const mark = "![x][" + label + "]";
    const text = mark + "\n\n" + opening + "[a\n" + next + "]: img.png";
    const { report, parse } = await example([text]);
    report.requests = [{
      id: "r1", segment_id: "s1", kind: "image", syntax: "full", token_sha256: sha256(mark),
      range: span(0, mark.length), target_range: span(text.indexOf("img.png"), text.length), target: "img.png",
      definition_range: span(mark.length + 2, text.length),
    }];
    assert.equal((await parse()).requests[0].target, "img.png");
  });
}
