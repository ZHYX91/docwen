"""Field and bookmark proofs must agree with visible native note payloads."""

from copy import deepcopy
from functools import cache
from io import BytesIO
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_plugin_document.shared.note_extraction import NoteExtractor
from docwen_plugin_document.to_markdown.converter import DocxToMarkdownConverter
from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter
from tests.support.markdown_dialect import dialect_context

pytestmark = pytest.mark.integration
Q = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


@pytest.fixture(scope="module")
def note_docx_bytes(tmp_path_factory):
    @cache
    def generate(kind: str) -> bytes:
        root = tmp_path_factory.mktemp(kind)
        label = "n" if kind == "footnote" else "endnote:n"
        source = root / "source.md"
        source.write_text(f"First[^{label}], again[^{label}].\n\n[^{label}]: Unique body.\n", encoding="utf-8")
        result = MdToDocxConverter().convert(dialect_context(root, source, "docx", {"input": {"typed_endnotes": True}}))
        assert result.success, result.error
        return Path(result.artifacts[0].staging_path).read_bytes()

    return generate


@pytest.fixture
def document(kind, note_docx_bytes):
    # Mutations in one case must never change the package opened by another.
    return Document(BytesIO(note_docx_bytes(kind)))


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("location", ["rPr", "nested_run"])
def test_fake_native_marker_cannot_authenticate_field(tmp_path, document, kind, location):
    reference = next(document.element.iter(Q + kind + "Reference"))
    run = reference.getparent()
    container = run.find(Q + "rPr") if location == "rPr" else etree.SubElement(run, Q + "r")
    assert container is not None
    container.append(reference)
    path = tmp_path / "fake-target.docx"
    document.save(path)
    loaded = Document(path)
    extractor = NoteExtractor(loaded, str(path))
    instruction = next(loaded.element.iter(Q + "instrText")).text
    assert extractor.get_noteref_text(instruction) is None


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("location", ["simple_field", "bookmark"])
@pytest.mark.parametrize("marker_case", ["valid", "unknown_type", "attribute", "text", "child"])
def test_proofing_markers_preserve_only_proven_note_identity(tmp_path, document, kind, location, marker_case):
    instruction = next(document.element.iter(Q + "instrText"))
    begin = instruction.getparent().getprevious()
    parts = [begin]
    for _ in range(4):
        parts.append(parts[-1].getnext())
    field = etree.Element(Q + "fldSimple", {Q + "instr": instruction.text})
    field.append(deepcopy(parts[3]))
    begin.addprevious(field)
    for run in parts:
        run.getparent().remove(run)
    marker = etree.Element(Q + "proofErr", {Q + "type": "spellStart"})
    if marker_case == "unknown_type":
        marker.set(Q + "type", "unknown")
    elif marker_case == "attribute":
        marker.set(Q + "extra", "1")
    elif marker_case == "text":
        marker.text = "invalid"
    elif marker_case == "child":
        etree.SubElement(marker, Q + "t").text = "invalid"
    if location == "simple_field":
        field.insert(0, marker)
        field.append(etree.Element(Q + "proofErr", {Q + "type": "spellEnd"}))
    else:
        reference = next(document.element.iter(Q + kind + "Reference"))
        reference.getparent().addprevious(marker)
        reference.getparent().addnext(etree.Element(Q + "proofErr", {Q + "type": "spellEnd"}))
    path = tmp_path / "proofing.docx"
    document.save(path)
    reverse = tmp_path / "reverse"
    reverse.mkdir()
    result = DocxToMarkdownConverter().convert(
        dialect_context(reverse, path, "md", {"output": MarkdownExtensions.obsidian().to_dict()})
    )
    assert result.success, result.error
    text = Path(result.artifacts[0].staging_path).read_text(encoding="utf-8")
    label = "[^1]" if kind == "footnote" else "[^endnote:1]"
    # One definition plus one native occurrence; only a proven field adds another.
    assert text.count(label) == (3 if marker_case == "valid" else 2), text
    assert text.count("Unique body.") == 1


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("wrapper_kind", ["sdt", "hyperlink", "smartTag", "customXml", "ins", "moveTo", "fldSimple"])
@pytest.mark.parametrize("malformed", [False, True])
def test_note_target_wrappers_preserve_only_well_formed_payload(tmp_path, document, kind, wrapper_kind, malformed):
    reference = next(document.element.iter(Q + kind + "Reference"))
    run = reference.getparent()
    wrapper = etree.Element(Q + wrapper_kind)
    if wrapper_kind in {"ins", "moveTo"}:
        wrapper.set(Q + "id", "7")
        wrapper.set(Q + "author", "Editor")
    elif wrapper_kind in {"smartTag", "customXml"}:
        wrapper.set(Q + "element", "example")
    elif wrapper_kind == "fldSimple":
        wrapper.set(Q + "instr", " QUOTE 1 ")
    run.addprevious(wrapper)
    if wrapper_kind == "sdt":
        properties = etree.SubElement(wrapper, Q + "sdtPr")
        etree.SubElement(properties, Q + "tag", {Q + "val": "Example"})
        content = etree.SubElement(wrapper, Q + "sdtContent")
        content.append(run)
        if malformed:
            # A run belongs in sdtContent, never beside it.
            etree.SubElement(wrapper, Q + "r")
    else:
        wrapper.append(run)
        if malformed:
            etree.SubElement(wrapper, Q + "drawing")
    _assert_full_note_roundtrip(tmp_path, document, kind, valid=not malformed)


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("property_name", ["b", "fldChar", "drawing", "proofErr"])
def test_note_target_run_formatting_is_validated(tmp_path, document, kind, property_name):
    reference = next(document.element.iter(Q + kind + "Reference"))
    properties = reference.getparent().find(Q + "rPr")
    assert properties is not None
    etree.SubElement(properties, Q + property_name)
    _assert_full_note_roundtrip(tmp_path, document, kind, valid=property_name == "b")


def _assert_full_note_roundtrip(tmp_path, document, kind, *, valid):
    path = tmp_path / "target-shape.docx"
    document.save(path)
    reverse = tmp_path / "reverse"
    reverse.mkdir()
    result = DocxToMarkdownConverter().convert(
        dialect_context(reverse, path, "md", {"output": MarkdownExtensions.obsidian().to_dict()})
    )
    assert result.success, result.error
    text = Path(result.artifacts[0].staging_path).read_text(encoding="utf-8")
    label = "[^1]" if kind == "footnote" else "[^endnote:1]"
    assert text.count(label) == (3 if valid else 2), text
    assert text.count("Unique body.") == 1


def test_note_target_rejects_a_wrapper_under_the_marker_run(tmp_path, round_trip_runtime):
    from tests.integration._round_trip_helper import md_to_docx

    source = tmp_path / "source.md"
    source.write_text("First[^n], again[^n].\n\n[^n]: Unique body.\n", encoding="utf-8")
    document = Document(md_to_docx(round_trip_runtime, source, tmp_path / "forward"))
    reference = next(document.element.iter(Q + "footnoteReference"))
    etree.SubElement(reference.getparent(), Q + "smartTag")
    _assert_full_note_roundtrip(tmp_path, document, "footnote", valid=False)


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("valid", [True, False])
def test_note_target_preserves_nested_format_revision_metadata(tmp_path, document, kind, valid):
    reference = next(document.element.iter(Q + kind + "Reference"))
    properties = reference.getparent().find(Q + "rPr")
    assert properties is not None
    etree.SubElement(properties, Q + "vanish", {Q + "val": " false "})
    change = etree.SubElement(properties, Q + "rPrChange", {Q + "id": "7", Q + "author": "Editor"})
    previous = etree.SubElement(change, Q + "rPr")
    etree.SubElement(previous, Q + ("i" if valid else "fldChar"))
    _assert_full_note_roundtrip(tmp_path, document, kind, valid=valid)


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("valid", [True, False])
def test_note_target_sdt_properties_have_typed_nested_structure(tmp_path, document, kind, valid):
    reference = next(document.element.iter(Q + kind + "Reference"))
    run = reference.getparent()
    wrapper = etree.Element(Q + "sdt")
    run.addprevious(wrapper)
    properties = etree.SubElement(wrapper, Q + "sdtPr")
    etree.SubElement(properties, Q + "alias", {Q + "val": "Label"})
    placeholder = etree.SubElement(properties, Q + "placeholder")
    etree.SubElement(placeholder, Q + ("docPart" if valid else "fldChar"), {Q + "val": "Placeholder"})
    etree.SubElement(wrapper, Q + "sdtContent").append(run)
    _assert_full_note_roundtrip(tmp_path, document, kind, valid=valid)


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("simple", [True, False])
@pytest.mark.parametrize("malformation", ["field", "duplicate-visibility"])
def test_note_field_cache_cannot_hide_payload_in_run_properties(tmp_path, document, kind, simple, malformation):
    instruction = next(document.element.iter(Q + "instrText"))
    begin = instruction.getparent().getprevious()
    parts = [begin]
    for _ in range(4):
        parts.append(parts[-1].getnext())
    properties = parts[3].find(Q + "rPr")
    assert properties is not None
    if malformation == "field":
        etree.SubElement(properties, Q + "fldChar")
    else:
        etree.SubElement(properties, Q + "vanish", {Q + "val": "false"})
        etree.SubElement(properties, Q + "vanish", {Q + "val": "true"})
    if simple:
        field = etree.Element(Q + "fldSimple", {Q + "instr": instruction.text})
        field.append(deepcopy(parts[3]))
        begin.addprevious(field)
        for run in parts:
            run.getparent().remove(run)
    _assert_full_note_roundtrip(tmp_path, document, kind, valid=False)


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("nested", [False, True])
def test_note_target_conflicting_visibility_properties_are_not_trusted(tmp_path, document, kind, nested):
    reference = next(document.element.iter(Q + kind + "Reference"))
    properties = reference.getparent().find(Q + "rPr")
    assert properties is not None
    if nested:
        change = etree.SubElement(properties, Q + "rPrChange", {Q + "id": "7", Q + "author": "Editor"})
        properties = etree.SubElement(change, Q + "rPr")
    etree.SubElement(properties, Q + "vanish", {Q + "val": "false"})
    etree.SubElement(properties, Q + "vanish", {Q + "val": "true"})
    _assert_full_note_roundtrip(tmp_path, document, kind, valid=False)


@pytest.mark.parametrize("label", ["1", "endnote:1"])
def test_note_target_in_hyperlink_roundtrip(tmp_path, label):
    from PIL import Image

    image = tmp_path / "image.png"
    Image.new("RGB", (8, 9), "green").save(image)
    source = tmp_path / "source.md"
    source.write_text(
        f"[link[^{label}]](https://example.org) again[^{label}].\n\n[^{label}]: Picture ![img](image.png)",
        encoding="utf-8",
    )
    forward = MdToDocxConverter().convert(
        dialect_context(tmp_path, source, "docx", {"input": {"typed_endnotes": True}})
    )
    assert forward.success, forward.error
    path = Path(forward.artifacts[0].staging_path)
    reverse = DocxToMarkdownConverter().convert(
        dialect_context(tmp_path, path, "md", {"output": MarkdownExtensions.obsidian().to_dict()})
    )
    assert reverse.success, reverse.error
    text = Path(reverse.artifacts[0].staging_path).read_text(encoding="utf-8")
    assert f"[link[^{label}]](https://example.org) again[^{label}]" in text, text
    assert text.count(f"[^{label}]") == 3
    assert text.count("Picture") == 1
    assert any(Path(item.staging_path).read_bytes() == image.read_bytes() for item in reverse.artifacts[1:])

    document = Document(path)
    link = next(document.element.iter(Q + "hyperlink"))
    bookmark = next(link.iter(Q + "bookmarkStart"))
    bookmark.tail = "invalid direct character data"
    instruction = next(document.element.iter(Q + "instrText")).text
    assert NoteExtractor(document, str(path)).get_noteref_text(instruction) is None
