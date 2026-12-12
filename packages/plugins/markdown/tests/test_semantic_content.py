"""Shared semantic ownership and diagnostics on the real Markdown export path."""

from hashlib import sha256
from zipfile import ZipFile

import pytest
from docx import Document
from PIL import Image

from docwen_core.links.missing_references import missing_image_references
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.semantic_document import (
    SemanticImage,
    SemanticLink,
    SemanticList,
    SemanticListItem,
    SemanticMarkdownSource,
    SemanticParagraph,
    SemanticQuote,
    SemanticSpan,
    SemanticTable,
    SemanticTableCell,
)
from docwen_plugin_markdown.document_semantics import annotate_table_semantics
from docwen_plugin_markdown.mistune_extensions import parse_markdown_text
from docwen_plugin_markdown.to_docx.content import freeze_markdown

from .test_analysis_consumption import _convert, _template

pytestmark = pytest.mark.contract


def test_list_and_link_owners_are_frozen():
    text = "> 2. [**hello** ![x](a.png)](https://example.org)\n"
    ast = parse_markdown_text(text)
    content = freeze_markdown(ast)
    ast.clear()
    assert not any("children" in metadata for metadata in content.properties.values())
    (image,) = [node for node in content.index.nodes if isinstance(node, SemanticImage)]
    owner = content.index.parent_of
    link = owner(image)
    assert isinstance(link, SemanticLink)
    assert isinstance(link.inlines[0], SemanticSpan)
    paragraph = owner(link)
    assert isinstance(paragraph, SemanticParagraph)
    item = owner(paragraph)
    assert isinstance(item, SemanticListItem)
    ordered = owner(item)
    assert isinstance(ordered, SemanticList) and ordered.ordered and ordered.start == 2
    assert isinstance(owner(ordered), SemanticQuote)
    assert image.alt == "x" and image.occurrence == 1
    assert content.word_blocks()[0]["type"] == "block_quote"


def test_table_uses_anchor_once():
    ast = parse_markdown_text(
        "| A | B |\n|---|---|\n| ![x](a.png) | < |\n", extensions=MarkdownExtensions(structural_tables=True)
    )
    nodes, diagnostics = annotate_table_semantics(ast)
    assert not diagnostics
    content = freeze_markdown(nodes)
    table = content.document.blocks[0]
    assert isinstance(table, SemanticTable)
    (image,) = [node for node in content.index.nodes if isinstance(node, SemanticImage)]
    paragraph = content.index.parent_of(image)
    assert isinstance(paragraph, SemanticParagraph)
    cell = content.index.parent_of(paragraph)
    assert isinstance(cell, SemanticTableCell)
    assert cell is table.anchor_at(1, 0)
    assert cell is table.anchor_at(1, 1)
    assert len(content.word_blocks()[0]["_document_semantics_table"]["anchors"]) == 3


def test_authored_range_of_each_shared_definition_survives(tmp_path, monkeypatch):
    from docwen_plugin_markdown.renderer import MdToDocxRenderer

    Image.new("RGB", (3, 3), "blue").save(tmp_path / "image.png")
    source = "😀 ![x][p] ![x][p]\n\n[p]: image.png"
    captured = []
    render = MdToDocxRenderer.render_content

    def record(self, content):
        captured.extend(n.source for n in content.index.nodes if isinstance(n, SemanticImage))
        return render(self, content)

    monkeypatch.setattr(MdToDocxRenderer, "render_content", record)
    result = _convert(tmp_path, _template(), [source], [{"input_id": "image.png"}] * 2)
    assert result.success, result.error
    assert captured == [
        SemanticMarkdownSource(
            "source", sha256(source.encode()).hexdigest(), i, i + 7, source.index("[p]:"), len(source)
        )
        for i in (2, 10)
    ]


def test_missing_definition_is_local_visible_and_diagnosed(tmp_path):
    first = "![x][p]\n\n[p]: a.png"
    second = "![x][p]"
    Image.new("RGB", (3, 3), "red").save(tmp_path / "a.png")
    result = _convert(tmp_path, _template(), [first, second], [{"input_id": "a.png"}])
    assert result.success, result.error
    (warning,) = [item for item in result.diagnostics if item.code == "docwen.markdown.image.reference_missing"]
    assert warning.source and warning.source.sha256 == sha256((first + "\n\n" + second).encode()).hexdigest()
    assert warning.range and warning.range.start == len(first) + 2
    doc = Document(result.artifacts[0].staging_path)
    assert len(doc.inline_shapes) == 1
    assert second in [paragraph.text for paragraph in doc.paragraphs]


def test_missing_reference_recognizer_excludes_protected_owners():
    text = "---\nfield: '![x][a]'\n---\n`![x][p]` <!-- ![x][p] --> \\![x][p] ![[x]] ![x](a.png)\n\n~~~\n![x][p]\n~~~\n\n![a][] ![b] ![c][p]"
    assert [text[r.start : r.end] for r in missing_image_references(text, MarkdownExtensions())] == [
        "![a][]",
        "![b]",
        "![c][p]",
    ]


def test_animated_webp_reports_static_projection(tmp_path):
    first = Image.new("RGB", (3, 3), "red")
    first.save(
        tmp_path / "a.webp",
        format="WEBP",
        save_all=True,
        append_images=[Image.new("RGB", (3, 3), "blue")],
        duration=100,
        lossless=True,
    )
    result = _convert(tmp_path, _template(), ["![x](a.webp)"], [{"input_id": "a.webp"}], media="image/webp")
    assert result.success, result.error
    (loss,) = [d for d in result.diagnostics if d.code == "docwen.markdown.image.animation_first_frame"]
    assert loss.range and loss.range.start == 0 and loss.range.end == 12
    with ZipFile(result.artifacts[0].staging_path) as archive:
        (media,) = [name for name in archive.namelist() if name.startswith("word/media/")]
        with Image.open(archive.open(media)) as embedded:
            assert embedded.format == "PNG" and embedded.convert("RGB").getpixel((0, 0)) == (255, 0, 0)


def test_anchor_handle_is_word_only():
    ast = parse_markdown_text("[here](docwen-navigation:unique)")
    content = freeze_markdown(ast, anchor_hints={"docwen-navigation:unique": "#title"})
    (link,) = [node for node in content.index.nodes if isinstance(node, SemanticLink)]
    assert (link.kind, link.target) == ("anchor", "#title")
    assert content.word_blocks()[0]["children"][0]["attrs"]["url"] == "docwen-navigation:unique"


def test_link_origins_survive_masks_repeated_urls_and_declared_aliases(tmp_path, monkeypatch):
    from docwen_plugin_markdown.renderer import MdToDocxRenderer

    original = MdToDocxRenderer.render_content
    captured = []

    def record(self, content):
        captured.extend(node.source for node in content.index.nodes if isinstance(node, SemanticLink))
        return original(self, content)

    monkeypatch.setattr(MdToDocxRenderer, "render_content", record)
    outer = "[![x](a.png)][r]"
    wiki = "[[Other|名]]"
    normal = "[x](https://example.org)"
    parts = [
        "😀 `" + normal + "` " + outer + " " + wiki + " " + normal + "\r\n\r\n[r]: https://example.org",
        "> - " + normal,
    ]
    source = "\n\n".join(parts)
    Image.new("RGB", (3, 3), "red").save(tmp_path / "a.png")
    result = _convert(tmp_path, _template(), parts, [{"input_id": "a.png"}, {"href": "https://example.org"}])
    assert result.success, result.error
    assert all(
        isinstance(s, SemanticMarkdownSource) and s.sha256 == sha256(source.encode()).hexdigest() for s in captured
    ), repr(captured)
    assert [source[s.start : s.end] for s in captured] == [outer, wiki, normal, normal]
    assert source[captured[0].definition_start : captured[0].definition_end] == "[r]: https://example.org"
    assert captured[-1].start == len(source) - len(normal)


def test_original_text_and_container_coordinates_after_preprocessing(tmp_path, monkeypatch):
    from docwen_core.models.semantic_document import SemanticBreak, SemanticText
    from docwen_plugin_markdown.renderer import MdToDocxRenderer

    original = MdToDocxRenderer.render_content
    captured = []

    def record(self, content):
        captured.extend(content.index.nodes)
        return original(self, content)

    monkeypatch.setattr(MdToDocxRenderer, "render_content", record)
    parts = [
        "\ufeff---\r\ntitle: ignored\r\n---\r\n# First {#first}\r\n\r\n> - 😀 **same**\\*\r\n>   [same](#first)\r\n> - same",
        "| A | B |\n|---|---|\n| same | a\\|b |\n\n[same][ref]\n\n[ref]: https://example.org",
    ]
    source = "\n\n".join(parts)
    result = _convert(tmp_path, _template(), parts, [])
    assert result.success, result.error

    def raw(node):
        span = node.source
        assert isinstance(span, SemanticMarkdownSource), node
        assert span.sha256 == sha256(source.encode()).hexdigest()
        return source[span.start : span.end]

    text = [n for n in captured if isinstance(n, SemanticText)]
    assert [raw(n) for n in text if n.value == "same"] == ["same"] * 5
    assert (
        len({n.source.start for n in text if n.value == "same" and isinstance(n.source, SemanticMarkdownSource)}) == 5
    )
    assert [raw(n) for n in text if n.value == "*"] == [r"\*"]
    assert [raw(n) for n in text if n.value == "|"] == [r"\|"]
    assert [raw(n) for n in captured if isinstance(n, SemanticBreak)] == ["\r\n"]
    assert [raw(n) for n in captured if isinstance(n, SemanticTableCell)] == ["A", "B", "same", r"a\|b"]
    assert [raw(n) for n in captured if isinstance(n, SemanticListItem)][1].startswith("- same")
    assert [raw(n) for n in captured if isinstance(n, SemanticLink)] == ["[same](#first)", "[same][ref]"]
    assert [raw(n) for n in text if n.value == "First"] == ["First"]
