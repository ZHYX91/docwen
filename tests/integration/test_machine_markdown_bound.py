"""Real Machine 2.1 sessions with independent source, attachment and DOCX checks."""

from __future__ import annotations

import io
import json
import os
from concurrent.futures import ThreadPoolExecutor
from hashlib import sha256
from pathlib import Path
from queue import Queue
from typing import Any, BinaryIO, cast
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml.ns import qn
from PIL import Image

from docwen_bundle.machine_factory import create_machine_server
from docwen_cli.machine.contracts import MachineContractValidator
from docwen_cli.machine.framing import FrameWriter, read_frame
from docwen_runtime.config import ConfigLoader

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]
ANALYZE = "analyze.markdown_source.resources"
BOUND = "convert.markdown_bound.to_docx"
ANALYSIS_MEDIA = "application/vnd.docwen.markdown-resource-requests+json"
DOCX_MEDIA = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


class _Frames(io.BytesIO):
    """The real FrameWriter flushes exactly one frame at a time, including worker events."""

    def __init__(self):
        super().__init__()
        self.frames: Queue[bytes] = Queue()

    def flush(self):
        self.frames.put(self.getvalue())
        self.seek(0)
        self.truncate()


class _Session:
    def __init__(self, writer: FrameWriter, output: _Frames, config: ConfigLoader):
        self.writer = writer
        self.output = output
        self.validator = MachineContractValidator()
        self.config = config
        self.last_id = 0
        hello = self.call(
            "initialize",
            {
                "protocol": {"name": "docwen.machine", "major": 2, "minor": 1},
                "client": {"name": "bound-integration", "version": "1.0.0"},
                "features": {"progress": True, "cancellation": True},
            },
        )
        assert hello["protocol"]["minor"] == 1
        templates = self.call("resource/list", {"kind": "templates", "target": "docx"})["resources"]
        self.template = next(item["id"] for item in templates if item["name"] == "English General Template")

    def read(self) -> dict[str, Any]:
        frame = io.BytesIO(self.output.frames.get(timeout=30))
        result = read_frame(frame)
        assert result is not None and read_frame(frame) is None
        self.validator.validate_message(result)
        return result

    def call(self, method, params, *, reject=False):
        self.last_id += 1
        self.writer.write({"jsonrpc": "2.0", "id": self.last_id, "method": method, "params": params})
        response = self.read()
        assert response.get("id") == self.last_id, response
        if reject:
            assert response["error"]["code"] == -32602, response
            return response["error"]["data"]["task_error"]
        assert "result" in response, response
        return response["result"]

    def plan(self, root, inputs, options, *, reject=False):
        root.mkdir()
        bound = "resource_bindings" in options
        result = self.call(
            "task/plan",
            {
                "capability_id": BOUND if bound else ANALYZE,
                "inputs": inputs,
                "options": options,
                "output": {
                    "staging_policy": "require_empty",
                    "staging_root": {"kind": "local_path", "path": str(root)},
                },
            },
            reject=reject,
        )
        assert not list(root.iterdir())
        return result

    def execute(self, root, plan, media):
        accepted = self.call("task/execute", {"plan_id": plan["plan_id"]})
        assert accepted["state"] == "accepted"
        sequence = 0
        while True:
            message = self.read()
            params = message["params"]
            assert params["task_id"] == accepted["task_id"] and params["sequence"] > sequence
            sequence = params["sequence"]
            if message["method"] != "task/progress":
                break
        assert message["method"] == "task/completed", message
        self.diagnostics = params.get("diagnostics", [])
        bundle = params["bundle"]
        assert bundle["schema"] == "docwen.artifact_bundle.v3" and bundle["task_id"] == accepted["task_id"]
        (artifact,) = bundle["artifacts"]
        (entry,) = bundle["entries"]
        assert entry["role"] == "primary" and entry["preferred"] and entry["artifact_id"] == artifact["artifact_id"]
        assert artifact["kind"] == "document" and artifact["media_type"] == media and bundle["relations"] == []
        path = (root / artifact["locator"]).resolve(strict=True)
        assert path.is_relative_to(root.resolve())
        payload = path.read_bytes()
        assert len(payload) == artifact["size_bytes"] and sha256(payload).hexdigest() == artifact["sha256"]
        return path


@pytest.fixture
def machine(tmp_path):
    config = ConfigLoader(
        user_dir=tmp_path / "configs", runtime_overrides={"logger": {"enable": False, "console_enable": False}}
    )
    output = _Frames()
    incoming, outgoing = os.pipe()
    with (
        os.fdopen(incoming, "rb") as reader,
        ThreadPoolExecutor(max_workers=1) as pool,
        os.fdopen(outgoing, "wb") as writer,
    ):
        server = create_machine_server(config_loader=config, reader=cast(BinaryIO, reader), writer=output)
        running = pool.submit(server.run)
        try:
            yield _Session(FrameWriter(cast(BinaryIO, writer)), output, config)
        finally:
            writer.close()
            assert running.result(timeout=30) == 0
            assert output.frames.empty(), "Unexpected frame after terminal response"


def _handle(path: Path, key: str, *, linked=False):
    data = path.read_bytes()
    return {
        "input_id": key,
        "role": "linked_resource" if linked else "source",
        "kind": "resource" if linked else "document",
        "logical_path": path.name,
        "locator": {"kind": "local_path", "path": str(path)},
        "media_type": "image/png" if linked else "text/markdown",
        "size_bytes": len(data),
        "sha256": sha256(data).hexdigest(),
    }


def _source(machine, root, *parts, filename="input.md"):
    source = root / filename
    source.write_bytes("\n\n".join(parts).encode())
    segments = []
    offset = 0
    for i, part in enumerate(parts, 1):
        end = offset + len(part)
        segments.append(
            {"id": f"s{i}", "range": {"start": offset, "end": end}, "sha256": sha256(part.encode()).hexdigest()}
        )
        offset = end + 2
    return _handle(source, "note"), {
        "template_name": machine.template,
        "markdown_extensions": {"input": {}},
        "source_segments": segments,
        "locale": "en_US",
    }


def _analyze(machine, root, *parts, filename="input.md"):
    source, options = _source(machine, root, *parts, filename=filename)
    staging = root / "analysis"
    plan = machine.plan(staging, [source], options)
    file = machine.execute(staging, plan, ANALYSIS_MEDIA)
    data = file.read_bytes()
    analysis = json.loads(data)
    assert analysis["schema"] == "docwen.markdown_resource_requests.v1"
    assert analysis["consumption"]["template_id"] == machine.template
    assert analysis["source_segments"] == options["source_segments"]
    assert analysis["source"]["sha256"] == source["sha256"]
    assert analysis["markdown_extensions"] == plan["effective_options"]["markdown_extensions"]
    text = "\n\n".join(parts)
    for i, item in enumerate(analysis["requests"], 1):
        assert item["id"] == f"r{i}"
        token = text[item["range"]["start"] : item["range"]["end"]]
        assert sha256(token.encode()).hexdigest() == item["token_sha256"]
    options["resource_bindings"] = {
        "schema": "docwen.markdown_resource_bindings.v1",
        "source": analysis["source"],
        "analysis_sha256": sha256(data).hexdigest(),
        "items": [],
    }
    return source, options, analysis["requests"]


def _picture(root, name, color):
    path = root / name
    Image.new("RGB", (8, 6), color).save(path)
    return _handle(path, name, linked=True)


def test_displayed_image_uses_only_declared_bytes(machine, tmp_path):
    source, options, requests = _analyze(machine, tmp_path, "😀e\u0301\r\n![图](image.png)\r\n")
    (request,) = requests
    assert request["range"] == {"start": 5, "end": 20}
    assert request["target"] == "image.png" and request["kind"] == "image"
    image = _picture(tmp_path, "declared.png", "red")
    _picture(tmp_path, "image.png", "blue")
    options["resource_bindings"]["items"] = [{"id": "r1", "input_id": image["input_id"]}]
    staging = tmp_path / "bound"
    docx = machine.execute(staging, machine.plan(staging, [image, source], options), DOCX_MEDIA)
    document = Document(str(docx))
    assert len(document.inline_shapes) == 1
    with ZipFile(docx) as package:
        (resource,) = (p for p in package.namelist() if p.startswith("word/media/"))
        assert sha256(package.read(resource)).hexdigest() == image["sha256"]


def test_segment_local_reference_and_heading_with_identical_spelling(machine, tmp_path):
    parts = [
        "# Overview\n\n[First jump](#Overview)\n\n![One][p]\n\n[p]: image.png",
        "# Overview\n\n[[#Overview|Second jump]]\n\n![Two][p]\n\n[p]: image.png",
    ]
    source, options, requests = _analyze(machine, tmp_path, *parts)
    assert [(r["segment_id"], r["syntax"], r["target"]) for r in requests] == [
        ("s1", "full", "image.png"),
        ("s2", "full", "image.png"),
    ]
    for segment, request in zip(options["source_segments"], requests, strict=True):
        definition = request["definition_range"]
        assert segment["range"]["start"] <= definition["start"] < definition["end"] <= segment["range"]["end"]
    red = _picture(tmp_path, "a.png", "red")
    blue = _picture(tmp_path, "b.png", "blue")
    options["resource_bindings"]["items"] = [
        {"id": "r1", "input_id": red["input_id"]},
        {"id": "r2", "input_id": blue["input_id"]},
    ]
    staging = tmp_path / "bound"
    result = machine.execute(staging, machine.plan(staging, [source, blue, red], options), DOCX_MEDIA)
    document = Document(str(result))
    media = [document.part.related_parts[blip.get(qn("r:embed"))].blob for blip in document.element.iter(qn("a:blip"))]
    assert [sha256(payload).hexdigest() for payload in media] == [red["sha256"], blue["sha256"]]
    headings = [p for p in document.paragraphs if p.text == "Overview"]
    assert len(headings) == 2
    # A template may contribute other bookmarks, including Word's _GoBack.
    names = [{mark.get(qn("w:name")) for mark in p._p.xpath("./w:bookmarkStart")} for p in headings]
    links = {
        "".join(t.text or "" for t in link.iter(qn("w:t"))): link.get(qn("w:anchor"))
        for link in document.element.iter(qn("w:hyperlink"))
    }
    assert links["First jump"] and links["First jump"] in names[0] - names[1]
    assert links["Second jump"] and links["Second jump"] in names[1] - names[0]


def test_missing_or_unbound_attachment_never_falls_back_to_a_sibling(machine, tmp_path):
    source, options, requests = _analyze(machine, tmp_path, "![Missing](sibling.png)")
    assert len(requests) == 1
    image = _picture(tmp_path, "sibling.png", "orange")
    missing = machine.plan(tmp_path / "missing", [source], options, reject=True)
    assert missing["code"] == "binding_count_mismatch"
    options["resource_bindings"]["items"] = [{"id": "r1", "input_id": "sibling.png"}]
    omitted = machine.plan(tmp_path / "omitted", [source], options, reject=True)
    assert omitted["code"] == "linked_input_invalid"
    Path(image["locator"]["path"]).unlink()
    absent = machine.plan(tmp_path / "absent", [source, image], options, reject=True)
    assert absent["code"] == "input_not_regular_file"


def test_same_token_changed_definition_invalidates_prior_binding(machine, tmp_path):
    source, options, requests = _analyze(machine, tmp_path, "![a][p]\n\n[p]: a.png")
    assert requests[0]["target"] == "a.png"
    updated, replacement = _source(machine, tmp_path, "![a][p]\n\n[p]: b.png")
    assert source["sha256"] != updated["sha256"]
    options["source_segments"] = replacement["source_segments"]
    options["resource_bindings"]["items"] = [{"id": "r1", "input_id": "old.png"}]
    missing = _picture(tmp_path, "old.png", "cyan")
    Path(missing["locator"]["path"]).unlink()
    failure = machine.plan(tmp_path / "stale", [missing, updated], options, reject=True)
    assert failure["code"] == "binding_source_mismatch"


def test_inherited_dialect_change_invalidates_empty_analysis(machine, tmp_path):
    source, options, requests = _analyze(machine, tmp_path, "Just some prose.")
    assert requests == []
    assert machine.config.set_value("conversion.markdown_extensions.input.extended_headings", True)
    failure = machine.plan(tmp_path / "dialect", [source], options, reject=True)
    assert failure["code"] == "analysis_digest_mismatch"


def test_attachment_change_after_bound_plan_is_not_executed(machine, tmp_path):
    source, options, _ = _analyze(machine, tmp_path, "![X](a.png)")
    image = _picture(tmp_path, "a.png", "red")
    options["resource_bindings"]["items"] = [{"id": "r1", "input_id": "a.png"}]
    staging = tmp_path / "bound"
    plan = machine.plan(staging, [source, image], options)
    _picture(tmp_path, "a.png", "blue")
    error = machine.call("task/execute", {"plan_id": plan["plan_id"]}, reject=True)
    assert error["code"] == "input_integrity_mismatch"
    assert not list(staging.iterdir())


@pytest.mark.parametrize(
    ("parts", "code"),
    [
        (("First ^same", "Second ^same"), "segment_duplicate_source_id"),
        (("\x60\x60\x60text\nleft open", "# Next\n\n![Next](x.png)"), "segment_unclosed_fence"),
    ],
)
def test_segment_conflicts_rejected_before_analysis_file(machine, tmp_path, parts, code):
    source, options = _source(machine, tmp_path, *parts)
    error = machine.plan(tmp_path / "conflict", [source], options, reject=True)
    assert error["code"] == code, error
    assert error["details"]["source"]["sha256"] == source["sha256"]
    locations = error["details"]["locations"]
    assert [p["segment_id"] for p in locations] == (["s1", "s2"] if code == "segment_duplicate_source_id" else ["s1"])
    text = "\n\n".join(parts)
    for p in locations:
        assert text[p["range"]["start"] : p["range"]["end"]] in ("^same", "\x60\x60\x60")


def test_wiki_navigation_and_linked_image_keep_their_distinct_targets(machine, tmp_path):
    source, options, requests = _analyze(
        machine, tmp_path, "\ufeff[[Other note|Open note]]\n\n[![icon](local.png)](https://example.test/help)"
    )
    assert [item["kind"] for item in requests] == ["wiki_navigation", "image"]
    assert requests[0]["range"]["start"] == 1
    href = "obsidian://open?vault=Test&file=Other%20note.md"
    picture = _picture(tmp_path, "declared.png", "orange")
    options["resource_bindings"]["items"] = [{"id": "r1", "href": href}, {"id": "r2", "input_id": picture["input_id"]}]
    staging = tmp_path / "bound"
    result = machine.execute(staging, machine.plan(staging, [source, picture], options), DOCX_MEDIA)
    document = Document(str(result))
    targets = {
        document.part.rels[link.get(qn("r:id"))].target_ref: link
        for link in document.element.iter(qn("w:hyperlink"))
        if link.get(qn("r:id"))
    }
    assert href in targets
    assert list(targets["https://example.test/help"].iter(qn("a:blip")))


def test_kept_images_and_unused_yaml_do_not_require_attachments(machine, tmp_path):
    assert machine.config.set_value("link.embed_links.markdown_image_mode", "keep")
    source, options, requests = _analyze(
        machine, tmp_path, '---\nnot_used_by_template: "[[Private note]]"\n---\n\n![Do not read](missing.png)'
    )
    assert not requests
    staging = tmp_path / "bound"
    result = machine.execute(staging, machine.plan(staging, [source], options), DOCX_MEDIA)
    document = Document(str(result))
    assert not document.inline_shapes
    assert "![Do not read](missing.png)" in "\n".join(p.text for p in document.paragraphs)


def test_analysis_plan_does_not_survive_a_consumption_change(machine, tmp_path):
    source, options = _source(machine, tmp_path, "![icon](a.png)")
    staging = tmp_path / "analysis"
    plan = machine.plan(staging, [source], options)
    assert machine.config.set_value("link.embed_links.markdown_image_mode", "remove")
    error = machine.call("task/execute", {"plan_id": plan["plan_id"]}, reject=True)
    assert error["code"] == "markdown_analysis_changed"
    assert not list(staging.iterdir())


def test_same_template_id_different_bytes_invalidates_empty_analysis(machine, tmp_path):
    from docwen_runtime.templates import TemplateManager

    manager = TemplateManager.default()
    custom = tmp_path / "custom.docx"
    document = Document()
    document.add_paragraph("Static template")
    document.save(custom)
    machine.template = manager.import_template(custom).id
    source, options, requests = _analyze(machine, tmp_path, "![unused](missing.png)")
    assert requests == []
    document.add_paragraph("Changed text, still no body marker")
    document.save(custom)
    assert manager.import_template(custom, replace_id=machine.template).id == machine.template
    error = machine.plan(tmp_path / "bound", [source], options, reject=True)
    assert error["code"] == "analysis_digest_mismatch"


def test_extensionless_source_and_empty_segment(machine, tmp_path):
    source, options, requests = _analyze(machine, tmp_path, "", "After empty", filename="snapshot")
    assert requests == []
    staging = tmp_path / "bound"
    docx = machine.execute(staging, machine.plan(staging, [source], options), DOCX_MEDIA)
    assert any("After empty" in p.text for p in Document(str(docx)).paragraphs)


def test_identical_occurrences_bind_by_id_not_literal_text(machine, tmp_path):
    source, options, requests = _analyze(machine, tmp_path, "![x](one.png)\n\n![x](one.png)\n\n![x](one.png)")
    assert len(requests) == 3 and len({item["token_sha256"] for item in requests}) == 1
    first = _picture(tmp_path, "first.png", "red")
    second = _picture(tmp_path, "second.png", "blue")
    options["resource_bindings"]["items"] = [
        {"id": r["id"], "input_id": image["input_id"]}
        for r, image in zip(requests, (first, second, first), strict=True)
    ]
    staging = tmp_path / "bound"
    result = machine.execute(staging, machine.plan(staging, [source, second, first], options), DOCX_MEDIA)
    document = Document(str(result))
    hashes = [
        sha256(document.part.related_parts[blip.get(qn("r:embed"))].blob).hexdigest()
        for blip in document.element.iter(qn("a:blip"))
    ]
    assert hashes == [first["sha256"], second["sha256"], first["sha256"]]


@pytest.mark.parametrize(
    ("mode", "fallback", "expected"),
    [
        ("keep", "extract_text", "[![alt](img.png)](#missing)"),
        ("remove", "extract_text", ""),
        ("extract_address", "extract_text", "#missing"),
        ("hyperlink", "keep", "[![alt](img.png)](#missing)"),
        ("hyperlink", "extract_address", "#missing"),
    ],
)
def test_hidden_image_label_needs_no_input_and_never_displays_a_private_handle(
    machine, tmp_path, mode, fallback, expected
):
    assert machine.config.set_value("link.non_embed_links.markdown_mode", mode)
    assert machine.config.set_value("link.non_embed_links.markdown_hyperlink_fallback", fallback)
    source, options, requests = _analyze(machine, tmp_path, "pre [![alt](img.png)](#missing) post")
    assert requests == []
    staging = tmp_path / "bound"
    document = Document(str(machine.execute(staging, machine.plan(staging, [source], options), DOCX_MEDIA)))
    assert not document.inline_shapes
    assert f"pre {expected} post" in [p.text for p in document.paragraphs]


def test_local_and_literal_embeds_and_comments_do_not_resolve_hidden_paths(machine, tmp_path):
    text = "%% ![hidden](x.png) %%\n\n![[#Section]] ![[#^id]] ![[Note]]\n\n[^unused]: ![](one.png) [[Go]]"
    source, options, requests = _analyze(machine, tmp_path, text)
    assert [r["target"] for r in requests] == ["Note"]
    options["resource_bindings"]["items"] = [{"id": "r1", "status": "literal"}]
    staging = tmp_path / "bound"
    document = Document(str(machine.execute(staging, machine.plan(staging, [source], options), DOCX_MEDIA)))
    assert not document.inline_shapes
    assert "![[#Section]] ![[#^id]] ![[Note]]" in [p.text for p in document.paragraphs]
    ranges = [d["range"] for d in machine.diagnostics if d["code"] == "docwen.markdown.embed.literal"]
    assert [text[item["start"] : item["end"]] for item in ranges] == ["![[#Section]]", "![[#^id]]", "![[Note]]"]
    assert ranges[-1] == requests[0]["range"]


def test_wiki_image_and_resolved_anchor_retain_clickable_images(machine, tmp_path):
    assert machine.config.set_value("link.non_embed_links.markdown_hyperlink_fallback", "keep")
    text = "# Target\n\n[![[a.png]]](https://example.org) [![alt](b.png)](#Target)"
    source, options, requests = _analyze(machine, tmp_path, text)
    assert [r["target"] for r in requests] == ["a.png", "b.png"]
    image = _picture(tmp_path, "shared.png", "red")
    options["resource_bindings"]["items"] = [{"id": r["id"], "input_id": image["input_id"]} for r in requests]
    staging = tmp_path / "bound"
    document = Document(str(machine.execute(staging, machine.plan(staging, [source, image], options), DOCX_MEDIA)))
    links = document.element.xpath(".//w:hyperlink[.//w:drawing]")
    assert len(links) == 2
    assert document.part.rels[links[0].get(qn("r:id"))].target_ref == "https://example.org"
    assert links[1].get(qn("w:anchor"))


@pytest.mark.parametrize("indent", ["    ", "\t"])
def test_note_indents_and_missing_reference_diagnostics(machine, tmp_path, indent):
    text = (
        f"a[^1] ![x][missing]\n\n[^1]: Title\n\n{indent}> ![blue](one.png)\n\n[^2]: ignored\n\n    ![hidden](none.png)"
    )
    source, options, requests = _analyze(machine, tmp_path, text)
    assert [r["target"] for r in requests] == ["one.png"]
    image = _picture(tmp_path, "shared.png", "red")
    options["resource_bindings"]["items"] = [{"id": "r1", "input_id": image["input_id"]}]
    staging = tmp_path / "bound"
    path = machine.execute(staging, machine.plan(staging, [source, image], options), DOCX_MEDIA)
    with ZipFile(path) as archive:
        xml = archive.read("word/footnotes.xml")
        assert b"<w:drawing" in xml and b"none.png" not in xml
    assert any(d["code"] == "docwen.markdown.image.reference_missing" for d in machine.diagnostics)


def test_nested_wiki_alias_sizes_preserve_the_outer_link_delimiters(machine, tmp_path):
    tokens = [
        "![[photo.png]]",
        "![[photo.png|Alt]]",
        "![[photo.png|240]]",
        r"![[photo.png\|Alias]]",
        r"![[photo.png\|180x96]]",
    ]
    wrappers = ["[{}](https://example.org)", "[{}][ref]"]
    text = (
        "\n\n".join(wrapper.format(token) for wrapper in wrappers for token in tokens)
        + "\n\n[ref]: https://example.org"
    )
    source, options, requests = _analyze(machine, tmp_path, text)
    assert [text[r["range"]["start"] : r["range"]["end"]] for r in requests] == tokens * 2
    assert [r["target"] for r in requests] == ["photo.png"] * len(tokens) * 2
    image = _picture(tmp_path, "file.png", "blue")
    options["resource_bindings"]["items"] = [{"id": r["id"], "input_id": image["input_id"]} for r in requests]
    staging = tmp_path / "bound"
    document = Document(str(machine.execute(staging, machine.plan(staging, [source, image], options), DOCX_MEDIA)))
    links = document.element.xpath(".//w:hyperlink[.//w:drawing]")
    assert len(links) == len(tokens) * 2, document.element.xml
    assert not any(p.text.strip() for p in document.paragraphs if p._p.xpath(".//w:drawing"))
    for link, (description, width, height) in zip(
        links,
        [
            ("photo.png", None, None),
            ("Alt", None, None),
            ("photo.png", 240, None),
            ("Alias", None, None),
            ("photo.png", 180, 96),
        ]
        * 2,
        strict=True,
    ):
        assert document.part.rels[link.get(qn("r:id"))].target_ref == "https://example.org"
        assert not list(link.iter(qn("w:t")))
        (properties,) = link.iter(qn("wp:docPr"))
        assert properties.get("descr") == description
        (extent,) = link.iter(qn("wp:extent"))
        if width:
            assert round(int(extent.get("cx")) / 9525) == width
        if height:
            assert round(int(extent.get("cy")) / 9525) == height


@pytest.mark.parametrize(("mode", "target"), [("hyperlink", "local.md"), ("extract_text", "https://example.org")])
def test_exposed_markdown_labels_bind_visible_wiki_after_fallback(machine, tmp_path, mode, target):
    assert machine.config.set_value("link.non_embed_links.markdown_mode", mode)
    text = f"[x [[Note]] y]({target})\n\n[![x](img.png) [[Note|Alias]]]({target})\n\n[x [[Note]] y][ref]\n\n[ref]: {target}"
    source, options, requests = _analyze(machine, tmp_path, text)
    assert [r["target"] for r in requests] == ["Note", "img.png", "Note", "Note"]
    href = "obsidian://open?vault=Test&file=Note.md"
    image = _picture(tmp_path, "declared.png", "red")
    options["resource_bindings"]["items"] = [
        {"id": r["id"], **({"input_id": image["input_id"]} if r["kind"] == "image" else {"href": href})}
        for r in requests
    ]
    staging = tmp_path / "bound"
    path = machine.execute(staging, machine.plan(staging, [source, image], options), DOCX_MEDIA)
    document = Document(str(path))
    links = list(document.element.iter(qn("w:hyperlink")))
    assert [document.part.rels[node.get(qn("r:id"))].target_ref for node in links] == [href] * 3
    assert ["".join(t.text for t in node.iter(qn("w:t"))) for node in links] == ["Note", "Alias", "Note"]
    assert len(document.inline_shapes) == 1


def test_active_outer_link_prevents_nested_navigation(machine, tmp_path):
    text = "[x [[Note]] y](https://example.org)\n\n[x [[Note]] y][ref]\n\n[ref]: https://example.org"
    source, options, requests = _analyze(machine, tmp_path, text)
    assert requests == []
    staging = tmp_path / "bound"
    path = machine.execute(staging, machine.plan(staging, [source], options), DOCX_MEDIA)
    document = Document(str(path))
    links = list(document.element.iter(qn("w:hyperlink")))
    assert [document.part.rels[node.get(qn("r:id"))].target_ref for node in links] == ["https://example.org"] * 2


def test_plan_rejects_excessive_quote_depth_before_requesting_protected_image(machine, tmp_path):
    source, options = _source(machine, tmp_path, "> " * 21 + "    ![demo](sample.png)")
    error = machine.plan(tmp_path / "depth", [source], options, reject=True)
    assert error["code"] == "markdown_container_depth_exceeded", error


@pytest.mark.parametrize("fallback", ["keep", "extract_address", "extract_text"])
def test_visible_wiki_heading_drives_text_and_image_navigation_in_each_segment(machine, tmp_path, fallback):
    assert machine.config.set_value("link.non_embed_links.markdown_hyperlink_fallback", fallback)
    parts = [
        "# [[Go|Target]]\n\n[go](#Target)\n\n[![img](a.png)](#Target)",
        "# [[Go|Target]]\n\n[no](#gotarget)\n\n[![lost](absent.png)](#gotarget)",
        "# [[Other|Target]]\n\n[yes](#target)\n\n[![img](b.png)](#target)",
    ]
    source, options, requests = _analyze(machine, tmp_path, *parts)
    visible_unlinked = fallback == "extract_text"
    expected = [("s1", "Go"), ("s1", "a.png"), ("s2", "Go")]
    if visible_unlinked:
        expected.append(("s2", "absent.png"))
    expected.extend([("s3", "Other"), ("s3", "b.png")])
    assert [(item["segment_id"], item["target"]) for item in requests] == expected
    image = _picture(tmp_path, "image.png", "blue")
    options["resource_bindings"]["items"] = [
        {
            "id": item["id"],
            **(
                {"href": "obsidian://open?vault=Test&file=" + item["target"] + ".md"}
                if item["kind"] == "wiki_navigation"
                else {"input_id": image["input_id"]}
            ),
        }
        for item in requests
    ]
    staging = tmp_path / "bound"
    path = machine.execute(staging, machine.plan(staging, [source, image], options), DOCX_MEDIA)
    document = Document(str(path))
    local = document.element.xpath(".//w:hyperlink[@w:anchor]")
    assert len(local) == 4
    anchors = [link.get(qn("w:anchor")) for link in local]
    assert anchors[0] == anchors[1] and anchors[2] == anchors[3] and anchors[0] != anchors[2]
    assert [bool(list(link.iter(qn("a:blip")))) for link in local] == [False, True, False, True]
    assert len(list(document.element.iter(qn("a:blip")))) == 2 + int(visible_unlinked)
    titles = [p for p in document.paragraphs if p.text == "Target"]
    assert len(titles) == 3
    for i, anchor in [(0, anchors[0]), (2, anchors[2])]:
        assert anchor in [b.get(qn("w:name")) for b in titles[i]._p.iter(qn("w:bookmarkStart"))]
    if fallback != "extract_text":
        visible = "[![lost](absent.png)](#gotarget)" if fallback == "keep" else "#gotarget"
        assert visible in [p.text for p in document.paragraphs]


@pytest.mark.parametrize("binding", ["literal", "image"])
def test_wiki_embed_heading_keys_do_not_depend_on_host_type(machine, tmp_path, binding):
    assert machine.config.set_value("link.non_embed_links.markdown_hyperlink_fallback", "keep")
    parts = [
        f"# ![[{name}|Alias]]\n\n[text](#{key})\n\n[![Y](check.png)](#{key})\n\n[![N](hidden.png)](#{wrong})"
        for name, key, wrong in [
            ("#Section", "sectionalias", "Alias"),
            ("Note", "notealias", "Alias"),
            ("img.png", "Alias", "imgpngalias"),
        ]
    ]
    source, options, requests = _analyze(machine, tmp_path, *parts)
    assert [(item["segment_id"], item["target"]) for item in requests] == [
        ("s1", "check.png"),
        ("s2", "Note"),
        ("s2", "check.png"),
        ("s3", "img.png"),
        ("s3", "check.png"),
    ]
    image = _picture(tmp_path, "image.png", "blue")
    options["resource_bindings"]["items"] = [
        {
            "id": item["id"],
            **(
                {"status": "literal"}
                if item["kind"] == "wiki_embed" and binding == "literal"
                else {"input_id": image["input_id"]}
            ),
        }
        for item in requests
    ]
    staging = tmp_path / "bound"
    path = machine.execute(staging, machine.plan(staging, [source, image], options), DOCX_MEDIA)
    document = Document(str(path))
    local = document.element.xpath(".//w:hyperlink[@w:anchor]")
    anchors = [link.get(qn("w:anchor")) for link in local]
    assert len(anchors) == 6 and anchors[::2] == anchors[1::2] and len(set(anchors)) == 3
    assert [bool(list(link.iter(qn("a:blip")))) for link in local] == [False, True] * 3
    assert len(list(document.element.iter(qn("a:blip")))) == 4 + int(binding == "image")
    assert sum(p.text.startswith("[![N](hidden.png)]") for p in document.paragraphs) == 3
    assert any(p.text == "![[Note|Alias]]" for p in document.paragraphs) == (binding == "literal")


def test_circular_heading_fallback_explains_how_to_break_the_cycle(machine, tmp_path):
    assert machine.config.set_value("link.non_embed_links.markdown_hyperlink_fallback", "keep")
    source, options = _source(machine, tmp_path, "# X\n\n# [![X](a.png)](#X)")
    error = machine.plan(tmp_path / "cycle", [source], options, reject=True)
    assert error["code"] == "markdown_heading_dependency_ambiguous", error
    assert "explicit heading ID" in error["message"]


def test_same_reference_in_other_segment_diagnoses_occurrence_and_local_definition(machine, tmp_path):
    first = "# One\n\n[text][r]\n\n[r]: #one"
    second = "> 😀 [text][r] [r][] [r]\r\n\r\n[r]: #one"
    source, options, requests = _analyze(machine, tmp_path, first, second)
    assert requests == []
    staging = tmp_path / "bound"
    path = machine.execute(staging, machine.plan(staging, [source], options), DOCX_MEDIA)
    doc = Document(str(path))
    assert len(doc.element.xpath(".//w:hyperlink[@w:anchor]")) == 1
    text = first + "\n\n" + second
    warnings = [d for d in machine.diagnostics if d["code"] == "docwen.markdown.navigation.unresolved"]
    assert len(warnings) == 3
    position = len(first) + 2 + len("> 😀 ")
    for warning, token in zip(warnings, ["[text][r]", "[r][]", "[r]"], strict=True):
        assert warning["source"] == options["resource_bindings"]["source"]
        assert warning["range"] == {"start": position, "end": position + len(token)}
        assert warning["related_ranges"] == [{"start": len(text) - len("[r]: #one"), "end": len(text)}]
        position += len(token) + 1
