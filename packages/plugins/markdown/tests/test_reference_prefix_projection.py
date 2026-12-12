"""Reference evidence survives composition and real bound footnote writing."""

from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from PIL import Image

from .test_analysis_consumption import _analyze, _convert, _template

pytestmark = pytest.mark.contract


def test_later_segment_bom_cannot_change_the_selected_definition():
    segment = "2. > ![x][a\n       > b]\n\n[a b]: a.png\n[a > b]: b.png"
    result = _analyze(_template(), segment, "\ufeff" + segment)
    first, second = result.requests
    for request in result.requests:
        assert request.target == "b.png"
        assert request.reference_prefixes == (3,)
        assert request.definition_prefixes == ()
    delta = len(segment) + 3
    assert second.range.start == first.range.start + delta
    assert second.target_range.start == first.target_range.start + delta
    assert first.definition_range is not None and second.definition_range is not None
    assert second.definition_range.start == first.definition_range.start + delta


@pytest.mark.parametrize("indent", ["    ", "\t", "  "])
@pytest.mark.parametrize("first_line", [True, False])
@pytest.mark.parametrize("syntax", ["full", "collapsed", "shortcut"])
def test_bound_note_continuation_uses_original_indent_and_writes_one_image(tmp_path, indent, first_line, syntax):
    prefix = "" if first_line else f"Body\n\n{indent}"
    label = f"[a\n{indent}b]"
    token = {"full": f"![x]{label}", "collapsed": f"!{label}[]", "shortcut": f"!{label}"}[syntax]
    text = f"Hi[^x]\n\n[^x]: {prefix}{token}\n\n[a b]: active.png\n\n    ![ignored](code.png)"
    template = _template()
    [item] = _analyze(template, text).requests
    assert item.target == "active.png" and item.syntax == syntax
    assert text[item.range.start : item.range.end] == token
    assert item.reference_prefixes == (len(indent),)
    _assert_bound_picture(tmp_path, template, text)


@pytest.mark.parametrize(
    ("token", "newline", "indent"),
    [
        ("![foo]({gap}x.png)", "\n", "    "),
        ("![foo{gap}bar](x.png)", "\r\n", "\t"),
        ('![foo](x.png{gap}"title")', "\n", "\t"),
        ('![foo{gap}bar]({gap}x.png{gap}"title")', "\r\n", "    "),
    ],
)
def test_bound_inline_image_with_note_indent(tmp_path, token, newline, indent):
    token = token.format(gap=newline + indent)
    text = f"Hi[^x]{newline}{newline}[^x]: {token}"
    template = _template()
    [item] = _analyze(template, text).requests
    assert text[item.range.start : item.range.end] == token
    assert text[item.target_range.start : item.target_range.end] == "x.png"
    _assert_bound_picture(tmp_path, template, text)


def _assert_bound_picture(tmp_path, template, text):
    Image.new("RGB", (3, 4), "red").save(tmp_path / "bound.png")
    result = _convert(tmp_path, template, [text], [{"input_id": "bound.png"}])
    assert result.success, result.error
    output = result.artifacts[0].staging_path
    assert len(Document(output)._element.xpath("//w:footnoteReference")) == 1
    with ZipFile(output) as archive:
        notes = etree.fromstring(archive.read("word/footnotes.xml"))
        [image] = notes.iter(qn("a:blip"))
        rels = etree.fromstring(archive.read("word/_rels/footnotes.xml.rels"))
        rel = next(rel for rel in rels if rel.get("Id") == image.get(qn("r:embed")))
        target = rel.get("Target")
        assert target
        assert archive.read("word/" + target) == (tmp_path / "bound.png").read_bytes()


def test_note_code_after_actual_indent_is_not_a_request():
    text = "Hi[^x]\n\n[^x]: Body\n\n        ![x][a b]\n\n[a b]: unused.png"
    assert not _analyze(_template(), text).requests


@pytest.mark.parametrize("token", ["%% before\r\n    ![foo](x.png) %%", "[![foo](\r\n\tx.png)](#missing)"])
def test_bound_note_indent_inside_non_consuming_span(tmp_path, token):
    source = f"Hi[^x]\r\n\r\n[^x]: {token}\r\n    after"
    template = _template()
    config = {"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep"}}}
    assert not _analyze(template, source, config=config).requests
    result = _convert(tmp_path, template, [source], [], config=config)
    assert result.success, result.error
    if "#missing" in token:
        [warning] = [d for d in result.diagnostics if d.code == "docwen.markdown.navigation.unresolved"]
        assert warning.range and source[warning.range.start : warning.range.end] == token
    with ZipFile(result.artifacts[0].staging_path) as archive:
        notes = etree.fromstring(archive.read("word/footnotes.xml"))
        assert not list(notes.iter(qn("a:blip")))
        assert "after" in "".join(map(str, notes.itertext()))
