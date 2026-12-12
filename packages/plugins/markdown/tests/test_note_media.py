"""Read the actual OPC relationships for images and links in notes."""

from xml.etree import ElementTree as etree
from zipfile import ZipFile

import pytest
from docx.oxml.ns import qn
from PIL import Image

from docwen_plugin_markdown.to_docx.notes import normalize_note_syntax

from .test_analysis_consumption import _convert, _template

pytestmark = pytest.mark.contract


def test_unused_note_source_ranges():
    text = "a[^1]\r\n\r\n[^1]: keep\r\n[^2]: drop\r\n\r\n  more\r\n\r\nend"
    unused = []
    assert normalize_note_syntax(text, unused_ranges=unused) == normalize_note_syntax(text)
    assert [text[start:end] for start, end in unused] == ["[^2]: drop\r\n\r\n  more"]


@pytest.mark.parametrize(("label", "kind"), [("1", "footnote"), ("endnote:1", "endnote")])
def test_note_media_relationships(tmp_path, label, kind):
    Image.new("RGB", (7, 8), "red").save(tmp_path / "one.png")
    source = f"a[^{label}]\n\n[^{label}]: ![](one.png) [[Go]]"
    result = _convert(
        tmp_path,
        _template(),
        [source],
        [{"input_id": "one.png"}, {"href": "https://example.org/Go"}],
        config={"conversion.markdown_extensions.input": {"typed_endnotes": True}},
    )
    assert result.success, result.error
    with ZipFile(result.artifacts[0].staging_path) as package:
        note = etree.fromstring(package.read(f"word/{kind}s.xml"))
        rels = etree.fromstring(package.read(f"word/_rels/{kind}s.xml.rels"))
        targets = {rel.get("Id"): rel for rel in rels}
        (drawing,) = note.iter(qn("a:blip"))
        (hyperlink,) = note.iter(qn("w:hyperlink"))
        image = drawing.attrib[qn("r:embed")]
        link = hyperlink.attrib[qn("r:id")]
        assert targets[link].get("Target") == "https://example.org/Go"
        assert targets[link].get("TargetMode") == "External"
        assert package.read("word/" + targets[image].attrib["Target"]) == (tmp_path / "one.png").read_bytes()
        assert "Go" in "".join(note.itertext())
        assert b"https://example.org/Go" not in package.read("word/_rels/document.xml.rels")


@pytest.mark.parametrize(("label", "kind"), [("1", "footnote"), ("endnote:1", "endnote")])
@pytest.mark.parametrize("destination", ["https://example.org", "#missing"])
def test_note_in_link_label_preserves_reference_and_media(tmp_path, label, kind, destination):
    Image.new("RGB", (7, 8), "red").save(tmp_path / "one.png")
    source = f"[**link[^{label}]** tail]({destination})\n\n[^{label}]: ![img](one.png)"
    result = _convert(
        tmp_path,
        _template(),
        [source],
        [{"input_id": "one.png"}],
        config={"conversion.markdown_extensions.input": {"typed_endnotes": True}},
    )
    assert result.success, result.error
    with ZipFile(result.artifacts[0].staging_path) as package:
        doc = etree.fromstring(package.read("word/document.xml"))
        (reference,) = doc.iter(qn(f"w:{kind}Reference"))
        assert reference.get(qn("w:id")) == "1"
        if destination.startswith("https:"):
            (link,) = doc.iter(qn("w:hyperlink"))
            assert reference in link.iter()
        assert "".join(node.text or "" for node in doc.iter(qn("w:t"))) == "link tail"
        notes = etree.fromstring(package.read(f"word/{kind}s.xml"))
        (note,) = [n for n in notes if n.get(qn("w:id")) == reference.get(qn("w:id"))]
        (drawing,) = note.iter(qn("a:blip"))
        rels = etree.fromstring(package.read(f"word/_rels/{kind}s.xml.rels"))
        (image,) = [rel for rel in rels if rel.get("Id") == drawing.get(qn("r:embed"))]
        assert package.read("word/" + image.attrib["Target"]) == (tmp_path / "one.png").read_bytes()


def test_linked_picture_in_repeated_note(tmp_path):
    Image.new("RGB", (6, 10), "blue").save(tmp_path / "one.png")
    source = "a[^1] b[^1]\n\n[^1]: [![blue](one.png)](https://example.org/)"
    result = _convert(tmp_path, _template(), [source], [{"input_id": "one.png"}])
    assert result.success, result.error
    with ZipFile(result.artifacts[0].staging_path) as package:
        note = etree.fromstring(package.read("word/footnotes.xml"))
        (hyperlink,) = note.iter(qn("w:hyperlink"))
        assert len(list(hyperlink.iter(qn("w:drawing")))) == 1
        assert len(list(note.iter(qn("w:drawing")))) == 1


def test_note_unresolved_heading_has_diagnostic(tmp_path):
    source = "a[^1]\n\n[^1]: [visible](#missing)"
    result = _convert(tmp_path, _template(), [source], [])
    assert result.success, result.error
    assert any(d.code == "MD2DOCX-NOTE-LINK-FALLBACK" for d in result.diagnostics)


def test_quoted_note_retains_picture_when_layout_is_flattened(tmp_path):
    Image.new("RGB", (6, 10), "blue").save(tmp_path / "one.png")
    source = "a[^1]\n\n[^1]: Title\n\n  > ![blue](one.png)"
    result = _convert(tmp_path, _template(), [source], [{"input_id": "one.png"}])
    assert result.success, result.error
    assert any(d.code == "MD2DOCX-NOTE-BLOCK-FALLBACK" for d in result.diagnostics)
    with ZipFile(result.artifacts[0].staging_path) as package:
        note = etree.fromstring(package.read("word/footnotes.xml"))
        assert len(list(note.iter(qn("w:drawing")))) == 1


def test_continuation_offsets_exclude_unreferenced_notes_and_code_indent():
    text = "a[^1]\r\n\r\n[^1]: keep\r\n  two\n   three\n    four\n\ttab\n        code\n[^2]: drop\n    unused"
    spans = []
    normalize_note_syntax(text, continuation_ranges=spans)
    assert [text[start:end] for start, end in spans] == ["  ", "   ", "    ", "\t", "    "]


@pytest.mark.parametrize(("label", "kind"), [("1", "footnote"), ("endnote:1", "endnote")])
def test_callout_note_keeps_label_and_linked_image(tmp_path, label, kind):
    Image.new("RGB", (6, 10), "blue").save(tmp_path / "one.png")
    source = f"a[^{label}]\n\n[^{label}]: > [!warning] Check\n  > [![blue](one.png)](https://example.org/) and $x$"
    result = _convert(
        tmp_path,
        _template(),
        [source],
        [{"input_id": "one.png"}],
        config={"conversion.markdown_extensions.input": {"typed_endnotes": True}},
    )
    assert result.success, result.error
    codes = [d.code for d in result.diagnostics]
    assert codes.count("CALLOUT-NOTE-TEXT") == 1
    assert "MD2DOCX-NOTE-BLOCK-FALLBACK" not in codes
    with ZipFile(result.artifacts[0].staging_path) as package:
        note = etree.fromstring(package.read(f"word/{kind}s.xml"))
        (hyperlink,) = note.iter(qn("w:hyperlink"))
        assert len(list(hyperlink.iter(qn("w:drawing")))) == 1
        assert len(list(note.iter(qn("w:br")))) == 1
        visible = "".join(note.itertext())
        assert "Warning: Check" in visible
        assert "and $x$" in visible


@pytest.mark.parametrize("reference", ["[go][l]", "[go][]", "[go]"])
@pytest.mark.parametrize("label,part", [("a", "footnotes"), ("endnote:a", "endnotes")])
def test_note_reference_binds_heading_in_its_own_segment(tmp_path, monkeypatch, reference, label, part):
    from docwen_core.models.semantic_document import SemanticMarkdownSource
    from docwen_plugin_markdown.navigation_links import DocxNavigationLinks

    key = "l" if reference == "[go][l]" else "go"
    segments = [
        f"# title\n\nX[^{label}]\n\n[^{label}]: {reference}\n\n[{key}]: #title",
        f"# second\r\n\r\n😀[^{label}]\r\n\r\n[^{label}]: same\r\n\r\n  > **{reference}**\r\n\r\n[{key}]: #second",
    ]
    captured = []
    anchor = DocxNavigationLinks._anchor

    def record(self, target, mode, fallback, original, origin):
        captured.append((target, original, origin))
        return anchor(self, target, mode, fallback, original, origin)

    monkeypatch.setattr(DocxNavigationLinks, "_anchor", record)
    result = _convert(
        tmp_path, _template(), segments, [], config={"conversion.markdown_extensions.input": {"typed_endnotes": True}}
    )
    assert result.success, result.error
    assert not any(d.code == "MD2DOCX-NOTE-LINK-FALLBACK" for d in result.diagnostics)
    source = "\n\n".join(segments)
    assert [(target, text) for target, text, _ in captured] == [("#title", reference), ("#second", reference)]
    for i, (target, _, origin) in enumerate(captured):
        assert isinstance(origin, SemanticMarkdownSource)
        base = 0 if i == 0 else len(segments[0]) + 2
        assert origin.start == base + segments[i].index(reference)
        assert source[origin.start : origin.end] == reference
        assert source[origin.definition_start : origin.definition_end] == f"[{key}]: {target}"
    with ZipFile(result.artifacts[0].staging_path) as package:
        document = etree.fromstring(package.read("word/document.xml"))
        notes = etree.fromstring(package.read(f"word/{part}.xml"))
        anchors = [link.attrib[qn("w:anchor")] for link in notes.iter(qn("w:hyperlink"))]
        bookmarks = [b.attrib[qn("w:name")] for b in document.iter(qn("w:bookmarkStart"))]
        assert len(set(anchors)) == 2 and anchors == [name for name in bookmarks if name.startswith("DWNav_")]


def test_unresolved_note_reference_does_not_use_another_segments_heading(tmp_path):
    segments = [
        "# title\n\nText[^a]\n\n[^a]: [go][l]\n\n[l]: #title",
        "😀[^a]\r\n\r\n[^a]: [go][l]\r\n\r\n[l]: #title",
    ]
    result = _convert(tmp_path, _template(), segments, [])
    assert result.success, result.error
    [warning] = [d for d in result.diagnostics if d.code == "docwen.markdown.navigation.unresolved"]
    source = "\n\n".join(segments)
    assert warning.range and warning.range.start == source.rindex("[go][l]")
    assert source[warning.range.start : warning.range.end] == "[go][l]"
    [definition] = warning.related_ranges
    assert definition.start == source.rindex("[l]: #title") and definition.end == len(source)
    with ZipFile(result.artifacts[0].staging_path) as package:
        notes = etree.fromstring(package.read("word/footnotes.xml"))
        assert len(list(notes.iter(qn("w:hyperlink")))) == 1
