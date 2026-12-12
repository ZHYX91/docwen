"""Machine 2.1 limits are scoped to a whole Markdown operation, not a JSON tree."""

from base64 import b64encode
from io import BytesIO

import pytest
from docx import Document
from PIL import Image

from docwen_core.links import DeclaredResourceResolver, _data_uri
from docwen_core.links._data_uri import InlineImageBudget
from docwen_core.markdown_analysis import MarkdownAnalysisError

from .test_analysis_consumption import _analyze, _convert, _template

pytestmark = pytest.mark.contract


def _image(color):
    stream = BytesIO()
    Image.new("RGB", (2, 2), color).save(stream, "PNG")
    data = stream.getvalue()
    return "data:image/png;base64," + b64encode(data).decode("ascii"), len(data)


def test_single_and_total_boundaries(monkeypatch):
    assert _data_uri._MAX_DATA_URI_IMAGE_BYTES == 10 * 1024 * 1024
    assert _data_uri._MAX_INLINE_DOCUMENT_BYTES == 32 * 1024 * 1024
    red, first = _image("red")
    blue, second = _image("blue")
    monkeypatch.setattr(_data_uri, "_MAX_DATA_URI_IMAGE_BYTES", first)
    template = _template()
    assert not _analyze(template, f"![x]({red})").requests
    monkeypatch.setattr(_data_uri, "_MAX_DATA_URI_IMAGE_BYTES", first - 1)
    with pytest.raises(MarkdownAnalysisError, match="inline_image_invalid"):
        _analyze(template, f"![x]({red})")
    monkeypatch.setattr(_data_uri, "_MAX_DATA_URI_IMAGE_BYTES", max(first, second))
    monkeypatch.setattr(_data_uri, "_MAX_INLINE_DOCUMENT_BYTES", first + second)
    notes = (f"![x]({red})", f"![x][r] ![b]({blue})\n\n[r]: {red}")
    assert not _analyze(template, *notes).requests
    monkeypatch.setattr(_data_uri, "_MAX_INLINE_DOCUMENT_BYTES", first + second - 1)
    with pytest.raises(MarkdownAnalysisError, match="inline_image_total_exceeded"):
        _analyze(template, *notes)
    assert not _analyze(template, notes[1].split()[1]).requests
    assert not _analyze(_template("plain"), *notes).requests


def test_bound_writer_reuses_validated_inline_bytes(tmp_path, monkeypatch):
    red, size = _image("red")
    monkeypatch.setattr(_data_uri, "_MAX_INLINE_DOCUMENT_BYTES", size)
    result = _convert(tmp_path, _template(), [f"![x]({red})", f"![x][p]\n\n[p]: {red}"], [])
    assert len(Document(result.artifacts[0].staging_path).inline_shapes) == 2


def test_writer_refuses_before_staging_and_leaves_legacy_unchanged(tmp_path, monkeypatch):
    red, size = _image("red")
    blue, _ = _image("blue")
    monkeypatch.setattr(_data_uri, "_MAX_INLINE_DOCUMENT_BYTES", size)
    resolver = DeclaredResourceResolver("n.md", {}, staging_dir=tmp_path, inline_budget=InlineImageBudget())
    first = resolver.resolve_image(f"![x]({red})", red)
    assert resolver.resolve_image(f"![y]({red})", red) == first
    with pytest.raises(MarkdownAnalysisError, match="inline_image_total_exceeded"):
        resolver.resolve_image(f"![b]({blue})", blue)
    assert len(list(tmp_path.iterdir())) == 1
    legacy = DeclaredResourceResolver("n.md", {}, staging_dir=tmp_path)
    assert legacy.resolve_image(f"![x]({red})", red)
    assert legacy.resolve_image(f"![b]({blue})", blue)


@pytest.mark.parametrize("prefix", ["> ", "1. ", "> 1. "])
def test_semantic_container_limit(prefix):
    template = _template()
    boundary = prefix * (20 if prefix != "> 1. " else 10)
    assert not _analyze(template, boundary + "text").requests
    with pytest.raises(MarkdownAnalysisError, match="markdown_container_depth_exceeded"):
        _analyze(template, "first", boundary + "> text")
    assert not _analyze(template, "~~~\n" + boundary + "> literal\n~~~").requests


def test_link_containers_and_literals():
    template = _template()
    nested = "[" * 129 + "text" + "](url)" * 129
    with pytest.raises(MarkdownAnalysisError, match="markdown_container_depth_exceeded"):
        _analyze(template, nested)
    assert not _analyze(template, "\x60" + nested + "\x60").requests


@pytest.mark.parametrize("depth", [20, 21, 22, 128])
@pytest.mark.parametrize("body", ["Hi", "    ![demo](sample.png)", "<pre>\n![demo](sample.png)\n</pre>"])
def test_block_nesting_beyond_writer_depth_rejected_before_resource_admission(body, depth):
    text = "\n".join("> " * depth + line for line in body.splitlines())
    if depth == 20:
        assert _analyze(_template(), text).requests == ()
    else:
        with pytest.raises(MarkdownAnalysisError, match="markdown_container_depth_exceeded"):
            _analyze(_template(), text)
    assert not _analyze(_template("No body"), text).requests


def test_quote_boundary_survives_word_projection(tmp_path, monkeypatch):
    from docwen_core.links._block_context import MAX_BLOCK_DEPTH
    from docwen_core.models.semantic_document import SemanticQuote
    from docwen_plugin_markdown.mistune_extensions import create_extended_markdown
    from docwen_plugin_markdown.renderer import MdToDocxRenderer

    parser = create_extended_markdown()
    assert parser.block.max_nested_level == MAX_BLOCK_DEPTH == 20
    captured = []
    original = MdToDocxRenderer.render_content

    def record(self, content):
        captured.append(sum(isinstance(node, SemanticQuote) for node in content.index.nodes))
        return original(self, content)

    monkeypatch.setattr(MdToDocxRenderer, "render_content", record)
    result = _convert(tmp_path, _template(), ["> " * 20 + "Hi"], [])
    assert result.success, result.error
    assert captured == [20]
    assert any(p.text == "Hi" for p in Document(result.artifacts[0].staging_path).paragraphs)
