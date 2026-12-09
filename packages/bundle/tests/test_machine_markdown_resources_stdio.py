"""Authored Markdown navigation and image resources through the public Machine protocol."""

from __future__ import annotations

import hashlib
import itertools
import subprocess
import sys
from pathlib import Path
from typing import BinaryIO, cast
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml.ns import qn
from PIL import Image
from tools.validate_contracts import validate_trace

from docwen_application.conversion_contracts import DOCX_MEDIA_TYPE
from docwen_cli.machine.framing import FrameWriter, read_frame

from ._machine_stdio_e2e_support import _assert_bundle_files, _request

pytestmark = [pytest.mark.e2e, pytest.mark.pr_gate]
MARKDOWN_CAPABILITY = "convert.markdown_source.to_docx"


def _input(path: Path, input_id: str, media_type: str, *, linked: bool = False) -> dict:
    data = path.read_bytes()
    return {
        "input_id": input_id,
        "kind": "resource" if linked else "document",
        "role": "linked_resource" if linked else "source",
        "logical_path": path.name,
        "locator": {"kind": "local_path", "path": str(path)},
        "media_type": media_type,
        "size_bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
    }


@pytest.fixture
def convert(tmp_path, monkeypatch):
    monkeypatch.setenv("DOCWEN_RUNTIME_ROOT", str(tmp_path / "runtime"))
    process = subprocess.Popen(
        [
            sys.executable,
            "-c",
            "from docwen_bundle.cli_entry import main; raise SystemExit(main(['serve', '--stdio']))",
        ],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    trace = []
    ids = itertools.count(1)

    try:
        assert process.stdin is not None and process.stdout is not None
        writer = FrameWriter(cast(BinaryIO, process.stdin))
        stdout = cast(BinaryIO, process.stdout)

        def read():
            message = read_frame(stdout)
            assert message is not None
            trace.append(message)
            return message

        def exchange(method, params):
            request_id = next(ids)
            request = _request(request_id, method, params)
            trace.append(request)
            writer.write(request)
            response = read()
            assert response.get("id") == request_id
            assert "result" in response, response
            return response["result"]

        exchange(
            "initialize",
            {
                "protocol": {"name": "docwen.machine", "major": 2, "minor": 0},
                "client": {"name": "markdown-regression-test", "version": "1"},
                "features": {"progress": True, "cancellation": True},
            },
        )

        def run(capability_id, inputs, staging, options):
            staging.mkdir()
            plan = exchange(
                "task/plan",
                {
                    "capability_id": capability_id,
                    "inputs": inputs,
                    "output": {
                        "staging_root": {"kind": "local_path", "path": str(staging)},
                        "staging_policy": "require_empty",
                    },
                    "options": options,
                },
            )
            assert exchange("task/execute", {"plan_id": plan["plan_id"]})["state"] == "accepted"
            while True:
                message = read()
                if message.get("method") in {"task/completed", "task/failed", "task/cancelled"}:
                    break
            assert message["method"] == "task/completed", message
            bundle = message["params"]["bundle"]
            _assert_bundle_files(bundle, staging)
            [artifact] = [artifact for artifact in bundle["artifacts"] if artifact["kind"] == "document"]
            return staging / artifact["locator"]

        yield run
        validate_trace(trace, requires_terminal=True)
    finally:
        if process.stdin is not None:
            process.stdin.close()
        try:
            process.wait(timeout=30)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait(timeout=5)
            raise
        assert process.stderr is not None
        assert process.stderr.read() == b""
        assert process.returncode == 0


def _embedded_images(path: Path) -> list[bytes]:
    with ZipFile(path) as archive:
        return [archive.read(name) for name in archive.namelist() if name.startswith("word/media/")]


@pytest.mark.parametrize(
    ("description", "expected_description", "image_mode"),
    [
        ("Figure", "Figure", "base64"),
        ("Line one\n\nLine two", "Line one Line two", "base64"),
        ("sales %% by year %%", "sales %% by year %%", "base64"),
        ("**Notice** [photo]", "**Notice** [photo]", "base64"),
        ("", "", "base64"),
        ("Total ] March", "Total ] March", "file"),
    ],
    ids=["plain", "multiline", "comment-delimiters", "inline-markup", "empty", "separate-file"],
)
def test_stdio_round_trips_word_image_descriptions(tmp_path, convert, description, expected_description, image_mode):
    image = tmp_path / "figure.png"
    Image.new("RGB", (9, 4), (36, 115, 198)).save(image)
    source = tmp_path / "source.docx"
    document = Document()
    document.add_paragraph("Sample with an embedded image.")
    picture = document.add_picture(str(image))
    picture._inline.docPr.set("descr", description)
    document.save(source)
    word_input = _input(source, "word", DOCX_MEDIA_TYPE)

    options = {"preserve_resources": True, "image_mode": image_mode}
    if image_mode == "file":
        options["image_link_style"] = "markdown_embed"
    markdown = convert(
        "convert.docx.to_markdown",
        [word_input],
        tmp_path / "markdown",
        options,
    )
    markdown_input = _input(markdown, "markdown", "text/markdown")
    inputs = [markdown_input]
    if image_mode == "file":
        [image_file] = list(markdown.parent.glob("*.png"))
        inputs.append(_input(image_file, "photo", "image/png", linked=True))
    else:
        assert "data:image/png;base64," in markdown.read_text(encoding="utf-8")
    result = convert(MARKDOWN_CAPABILITY, inputs, tmp_path / "word", {})

    assert _embedded_images(result) == [image.read_bytes()]
    [restored_picture] = Document(str(result)).inline_shapes
    assert restored_picture._inline.docPr.get("descr") == expected_description
    assert _input(source, "word", DOCX_MEDIA_TYPE) == word_input
    assert _input(markdown, "markdown", "text/markdown") == markdown_input


@pytest.mark.parametrize(
    "reference_section", ["", "\n[manual]: https://example.invalid/manual\n"], ids=["plain", "reference"]
)
def test_stdio_preserves_quoted_and_linked_images(tmp_path, convert, reference_section):
    image = tmp_path / "photo.png"
    Image.new("RGB", (9, 4), "purple").save(image)
    source = tmp_path / "source.md"
    badge = "![Badge](authored-badge.png)"
    href = "https://example.invalid/badge"
    source.write_text(
        f"> ![Quoted](photo.png\n> =20x10)\n\nRead the [manual][manual].\n\n[{badge}]({href})\n{reference_section}",
        encoding="utf-8",
    )
    source_input = _input(source, "markdown", "text/markdown")
    result = convert(
        MARKDOWN_CAPABILITY,
        [source_input, _input(image, "photo", "image/png", linked=True)],
        tmp_path / "docx",
        {
            "markdown_resource_bindings": {
                "authored_sha256": source_input["sha256"],
                "images": [{"authored_token": badge, "logical_path": image.name}],
            }
        },
    )

    document = Document(str(result))
    [quoted_image] = document.inline_shapes
    assert (quoted_image.width, quoted_image.height) == (20 * 9525, 10 * 9525)
    [image_link] = [
        hyperlink for hyperlink in document.element.iter(qn("w:hyperlink")) if hyperlink.xpath(".//w:drawing")
    ]
    relationship_id = image_link.get(qn("r:id"))
    assert relationship_id
    assert document.part.rels[relationship_id].target_ref == href
    assert _embedded_images(result) == [image.read_bytes()]


def test_stdio_authenticates_first_blockquote_after_bom(tmp_path, convert):
    image = tmp_path / "photo.png"
    Image.new("RGB", (12, 6), "navy").save(image)
    source = tmp_path / "source.md"
    token = "![Quoted](authored.png\r\n> =20x10)"
    source.write_bytes(f"\ufeff> {token}\r\n".encode())
    source_input = _input(source, "markdown", "text/markdown")

    result = convert(
        MARKDOWN_CAPABILITY,
        [source_input, _input(image, "photo", "image/png", linked=True)],
        tmp_path / "docx",
        {
            "markdown_resource_bindings": {
                "authored_sha256": source_input["sha256"],
                "images": [{"authored_token": token, "logical_path": image.name}],
            }
        },
    )

    assert _embedded_images(result) == [image.read_bytes()]
    [quoted_image] = Document(str(result)).inline_shapes
    assert (quoted_image.width, quoted_image.height) == (20 * 9525, 10 * 9525)
    assert _input(source, "markdown", "text/markdown") == source_input


def test_stdio_default_word_round_trip_keeps_drawing_in_link_label(tmp_path, convert):
    image = tmp_path / "photo.png"
    Image.new("RGB", (12, 6), "navy").save(image)
    source = tmp_path / "source.md"
    url = "https://example.invalid/badge"
    source.write_text(f"Before [badge ![Alt](photo.png) text]({url}) after.\n", encoding="utf-8")
    word = convert(
        MARKDOWN_CAPABILITY,
        [_input(source, "markdown", "text/markdown"), _input(image, "photo", "image/png", linked=True)],
        tmp_path / "word",
        {},
    )
    exported = convert(
        "convert.docx.to_markdown",
        [_input(word, "word", DOCX_MEDIA_TYPE)],
        tmp_path / "markdown",
        {},
    )
    [resource] = list(exported.parent.glob("*.png"))
    assert f"[badge ![Alt]({resource.name}) text]({url})" in exported.read_text(encoding="utf-8")
    result = convert(
        MARKDOWN_CAPABILITY,
        [_input(exported, "markdown", "text/markdown"), _input(resource, "photo", "image/png", linked=True)],
        tmp_path / "restored",
        {},
    )

    assert _embedded_images(result) == [image.read_bytes()]
    document = Document(str(result))
    [link] = [element for element in document.element.iter(qn("w:hyperlink")) if element.xpath(".//w:drawing")]
    relationship_id = link.get(qn("r:id"))
    assert relationship_id
    assert document.part.rels[relationship_id].target_ref == url


def test_stdio_resolves_explicit_anchors_on_identical_heading_titles(tmp_path, convert):
    source = tmp_path / "replies.md"
    source.write_text(
        "# Overview {#reply-one}\n\n[First reply](#reply-one)\n\n---\n\n"
        "# Overview {#reply-two}\n\n[[#reply-two|Second reply]]\n",
        encoding="utf-8",
    )
    result = convert(MARKDOWN_CAPABILITY, [_input(source, "markdown", "text/markdown")], tmp_path / "word", {})

    document = Document(str(result))
    headings = [paragraph for paragraph in document.paragraphs if paragraph.text == "Overview"]
    assert len(headings) == 2
    assert all(paragraph.style and paragraph.style.style_id == "Heading1" for paragraph in headings)
    [first], [second] = [paragraph._p.xpath("./w:bookmarkStart") for paragraph in headings]
    first_name = first.get(qn("w:name"))
    second_name = second.get(qn("w:name"))
    assert first_name and second_name
    assert first_name != second_name
    links = {
        "".join(node.text or "" for node in link.iter(qn("w:t"))): link.get(qn("w:anchor"))
        for link in document.element.iter(qn("w:hyperlink"))
    }
    assert links == {"First reply": first_name, "Second reply": second_name}
