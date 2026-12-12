"""Read real Word packages, checking semantic ancestry before Markdown projection."""

from __future__ import annotations

import hashlib

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

from docwen_core.models.semantic_document import (
    SemanticDocxSource,
    SemanticImage,
    SemanticLink,
    SemanticList,
    SemanticListItem,
    SemanticOCR,
    SemanticParagraph,
    SemanticTable,
    SemanticText,
    index_semantic_document,
)
from docwen_core.text import ocr

from ._to_markdown_standard_parity_support import _convert_document_fixture_to_markdown, _inject_numpr

pytestmark = pytest.mark.unit


def test_linked_repeated_image_owns_distinct_ocr_in_one_ordered_item(tmp_path, monkeypatch, trees):
    picture = tmp_path / "badge.png"
    Image.new("RGB", (3, 3)).save(picture)
    doc = Document()
    first, middle, child, last = [doc.add_paragraph(value) for value in ("start", "body", "nested", "tail")]
    for para in (first, middle, child, last):
        _inject_numpr(para, num_id="5", ilvl=int(para is child))
    middle.add_run().add_picture(str(picture))
    native = middle.add_run()
    native.add_picture(str(picture))
    link = OxmlElement("w:hyperlink")
    target = "https://example.invalid/diagram"
    link.set(qn("r:id"), doc.part.relate_to(target, RT.HYPERLINK, is_external=True))
    link.append(native._r)
    middle._p.append(link)
    calls = []

    def recognize(*args, **kwargs):
        calls.append(1)
        return ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="same result")

    monkeypatch.setattr(ocr, "run_ocr_outcome", recognize)
    output = _convert_document_fixture_to_markdown(
        tmp_path,
        doc,
        request_id="linked-repeat",
        options={
            "to_md_enable_ocr": True,
            "to_md_keep_images": True,
            "ocr_placement": "main_md",
        },
    )
    [tree] = trees
    [ordered] = tree.blocks
    assert isinstance(ordered, SemanticList) and ordered.ordered and len(ordered.items) == 3
    paragraph, sub = ordered.items[1].blocks
    assert isinstance(paragraph, SemanticParagraph) and isinstance(sub, SemanticList) and sub.level == 1
    text, a, bound = paragraph.inlines
    assert isinstance(text, SemanticText) and text.value == "body"
    assert isinstance(bound, SemanticLink) and bound.target == target
    [b] = bound.inlines
    assert isinstance(a, SemanticImage) and isinstance(b, SemanticImage)
    assert isinstance(a.source, SemanticDocxSource) and isinstance(b.source, SemanticDocxSource)
    assert a.source.path != b.source.path and a.source.order < b.source.order
    assert a.source.relationship_id == b.source.relationship_id
    assert a.source.sha256 == hashlib.sha256((tmp_path / "linked-repeat.docx").read_bytes()).hexdigest()
    assert a.occurrence != b.occurrence and a.resource_id != b.resource_id
    index = index_semantic_document(tree)
    assert index.parent_of(b) is bound and index.parent_of(a) is paragraph
    assert isinstance(a.ocr, SemanticOCR) and isinstance(b.ocr, SemanticOCR)
    assert a.ocr is not b.ocr and index.parent_of(b.ocr) is b and calls == [1]
    assert output.count("same result") == 2 and output.count(target) == 1
    assert output.index(target) < output.index("same result") < output.index("nested") < output.index("tail")


def test_sdt_table_merge_only_anchor_has_picture_and_nested_list(tmp_path, trees):
    picture = tmp_path / "badge.png"
    Image.new("RGB", (3, 3)).save(picture)
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Heading"
    cell = table.cell(1, 0).merge(table.cell(1, 1))
    para = cell.paragraphs[0]
    _inject_numpr(para, num_id="5")
    para.add_run("inside").bold = True
    para.add_run().add_picture(str(picture))
    nested = cell.add_table(rows=1, cols=1)
    nested.cell(0, 0).text = "inner"
    sdt = OxmlElement("w:sdt")
    content = OxmlElement("w:sdtContent")
    table._tbl.addprevious(sdt)
    sdt.append(content)
    content.append(table._tbl)
    output = _convert_document_fixture_to_markdown(
        tmp_path,
        doc,
        request_id="sdt-merge",
        options={"to_md_keep_images": True, "markdown_extensions": {"output": {"structural_tables": False}}},
    )
    [tree] = trees
    [matrix] = tree.blocks
    assert isinstance(matrix, SemanticTable)
    left = matrix.anchor_at(1, 0)
    assert left is matrix.anchor_at(1, 1)
    listing, inner, *_ = left.blocks
    assert isinstance(inner, SemanticTable) and isinstance(listing, SemanticList)
    [item] = listing.items
    assert isinstance(item, SemanticListItem)
    [block] = item.blocks
    assert isinstance(block, SemanticParagraph)
    text, image = block.inlines
    assert isinstance(text, SemanticText) and text.bold and isinstance(image, SemanticImage)
    assert output.count("![") == 1 and "inner" in output


def test_hidden_and_deleted_pictures_are_never_recognized_or_exported(tmp_path, monkeypatch, trees):
    picture = tmp_path / "badge.png"
    Image.new("RGB", (3, 3)).save(picture)
    doc = Document()
    para = doc.add_paragraph("visible")
    hidden = para.add_run()
    hidden.add_picture(str(picture))
    hidden.font.hidden = True
    deleted = para.add_run()
    deleted.add_picture(str(picture))
    change = OxmlElement("w:del")
    change.append(deleted._r)
    para._p.append(change)
    monkeypatch.setattr(ocr, "run_ocr_outcome", lambda *a, **kw: pytest.fail("excluded drawing reached OCR"))
    output = _convert_document_fixture_to_markdown(
        tmp_path, doc, request_id="excluded", options={"to_md_keep_images": True, "to_md_enable_ocr": True}
    )
    assert "visible" in output and "![" not in output
    assert not list((tmp_path / "excluded-staging").glob("*.png"))
    assert not any(isinstance(n, SemanticImage) for n in index_semantic_document(trees[0]).nodes)


@pytest.mark.parametrize("failure", ["external", "corrupt", "missing"])
def test_required_media_failure_does_not_publish_images_or_ocr(tmp_path, monkeypatch, failure):
    from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _request_policy

    picture = tmp_path / "sample.png"
    Image.new("RGB", (4, 5)).save(picture)
    doc = Document()
    para = doc.add_paragraph("local")
    para.add_run().add_picture(str(picture))
    [blip] = para._p.xpath(".//a:blip")
    if failure == "external":
        del blip.attrib[qn("r:embed")]
        blip.set(qn("r:link"), doc.part.relate_to("https://example.invalid/file.png", RT.IMAGE, is_external=True))
    elif failure == "corrupt":
        doc.part.related_parts[blip.get(qn("r:embed"))]._blob = b"not an image"
    else:
        blip.set(qn("r:embed"), "rId999999")

    path = tmp_path / "request.docx"
    doc.save(str(path))
    monkeypatch.setattr(ocr, "run_ocr_outcome", lambda *a, **kw: pytest.fail("unverified data reached OCR"))
    request = _context(
        tmp_path,
        path,
        request_id="required-media",
        config=_request_policy(),
        options={"to_md_keep_images": True, "to_md_enable_ocr": True},
    )
    result = DocumentPlugin().convert(request)
    assert not result.success and not result.artifacts
    assert not list((tmp_path / "staging-required-media").glob("*.png"))


def test_embedded_svg_is_preserved_without_rasterization(tmp_path, trees):
    from zipfile import ZipFile

    from docx.opc.packuri import PackURI
    from docx.opc.part import Part

    png = tmp_path / "drawing.png"
    Image.new("RGB", (2, 3)).save(png)
    svg = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 3 3"><circle cx="1" cy="1" r="1"/></svg>'
    doc = Document()
    para = doc.add_paragraph("vector")
    para.add_run().add_picture(str(png))
    [blip] = para._p.xpath(".//a:blip")
    part = Part(PackURI("/word/media/vector.svg"), "image/svg+xml", svg, doc.part.package)
    blip.set(qn("r:embed"), doc.part.relate_to(part, RT.IMAGE))
    output = _convert_document_fixture_to_markdown(
        tmp_path, doc, request_id="vector", options={"to_md_keep_images": True}
    )
    with ZipFile(tmp_path / "vector.docx") as package:
        assert package.read("word/media/vector.svg") == svg
    [resource] = (tmp_path / "vector-staging").glob("*.svg")
    assert resource.name in output and resource.read_bytes() == svg
    [node] = [item for item in index_semantic_document(trees[0]).nodes if isinstance(item, SemanticImage)]
    assert node.resource_id == resource.name


@pytest.mark.parametrize("where", ["body", "table", "header", "footer"])
def test_textbox_image_uses_own_part_once(tmp_path, monkeypatch, trees, where):
    from copy import deepcopy

    from lxml import etree

    from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result, _request_policy

    doc = Document()
    doc.add_paragraph("before")
    if where == "table":
        host = doc.add_table(rows=1, cols=1).cell(0, 0)
    elif where in ("header", "footer"):
        host = getattr(doc.sections[0], where)
    else:
        host = doc
    anchor = host.add_paragraph("anchor")
    nested = host.add_paragraph()
    png = tmp_path / "badge.png"
    Image.new("RGB", (3, 3)).save(png)
    nested.add_run().add_picture(str(png))
    mc = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    alternate = etree.SubElement(anchor.add_run()._r, mc + "AlternateContent")
    choice = etree.SubElement(alternate, mc + "Choice", Requires="wps")
    drawing = etree.SubElement(choice, qn("w:drawing"))
    textbox = etree.SubElement(drawing, "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}txbx")
    content = etree.SubElement(textbox, qn("w:txbxContent"))
    content.append(nested._p)
    etree.SubElement(content, qn("w:altChunk"))
    fallback = etree.SubElement(alternate, mc + "Fallback")
    fallback.append(deepcopy(nested._p.xpath(".//w:drawing")[0]))
    hidden = anchor.add_run()
    hidden.font.hidden = True
    hidden._r.append(deepcopy(alternate))
    doc.add_paragraph("after")
    path = tmp_path / "textbox.docx"
    doc.save(str(path))
    monkeypatch.setattr(
        ocr, "run_ocr_outcome", lambda *a, **kw: ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="recognized")
    )
    policy = _request_policy()
    policy["export"]["to_md_image_extraction_mode"] = "file"
    result = DocumentPlugin().convert(
        _context(
            tmp_path,
            path,
            request_id="textbox",
            config=policy,
            options={"to_md_enable_ocr": True, "to_md_keep_images": True, "ocr_placement": "main_md"},
        )
    )
    output = _markdown_from_result(result)
    [node] = [item for item in index_semantic_document(trees[0]).nodes if isinstance(item, SemanticImage)]
    assert isinstance(node.source, SemanticDocxSource)
    assert node.source.part_uri == str(host.part.partname)
    assert node.resource_id and output.count(node.resource_id) == output.count("recognized") == 1
    assert (output.index("recognized") < output.index("after")) == (where in ("body", "table"))
    [loss] = [item for item in result.diagnostics if item.code == "DOCX-TEXTBOX-UNSUPPORTED"]
    assert node.source.part_uri in loss.location and "txbxContent" in loss.location


def test_title_skip_is_bound_to_paragraph_not_outer_sdt_index(tmp_path):
    doc = Document()
    wrapper = OxmlElement("w:sdt")
    content = OxmlElement("w:sdtContent")
    wrapper.append(content)
    [root] = doc.element.xpath("./w:body")
    root.insert(0, wrapper)
    for word in ("first", "second"):
        content.append(doc.add_paragraph(word)._p)
    doc.add_paragraph("cover", style="Title")
    doc.add_paragraph("tail")
    output = _convert_document_fixture_to_markdown(tmp_path, doc, request_id="sdt-title")
    body = output.rsplit("---", 1)[-1]
    assert "cover" in output and "cover" not in body
    assert body.split() == ["first", "second", "tail"]


@pytest.mark.parametrize("style", ["Normal", "Title", "Subtitle"])
@pytest.mark.parametrize("keep", [False, True])
def test_drawing_click_and_metadata_media(tmp_path, monkeypatch, trees, style, keep):
    picture = tmp_path / "icon.png"
    Image.new("RGB", (2, 3)).save(picture)
    doc = Document()
    paragraph = doc.add_paragraph("cover", style)
    paragraph.add_run().add_picture(str(picture))
    [props] = paragraph._p.xpath(".//wp:docPr")
    click = OxmlElement("a:hlinkClick")
    target = "https://example.org/read(a)?x=1&y=2"
    rid = doc.part.relate_to(target, RT.HYPERLINK, is_external=True)
    click.set(qn("r:id"), rid)
    props.append(click)
    doc.add_paragraph("tail")
    monkeypatch.setattr(
        ocr, "run_ocr_outcome", lambda *a, **kw: ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="recognized")
    )
    output = _convert_document_fixture_to_markdown(
        tmp_path,
        doc,
        request_id="click",
        options={"to_md_keep_images": keep, "to_md_enable_ocr": True, "ocr_placement": "main_md"},
    )
    [link] = [item for item in index_semantic_document(trees[0]).nodes if isinstance(item, SemanticLink)]
    assert link.target == target and isinstance(link.inlines[0], SemanticImage)
    assert isinstance(link.source, SemanticDocxSource) and link.source.relationship_id == rid
    assert output.count("recognized") == 1 and output.index("recognized") < output.index("tail")
    assert output.count("](<https://example.org/read(a)?x=1&amp;y=2>)") == int(keep)
    if style != "Normal":
        assert "cover" not in output.rsplit("---", 1)[-1]


@pytest.mark.parametrize("kind", ["footnote", "endnote"])
@pytest.mark.parametrize("zip_only", [False, True])
def test_note_image_reads_own_relationship_and_places_ocr_inside_definition(tmp_path, monkeypatch, kind, zip_only):
    from zipfile import ZipFile

    from docx.opc.constants import CONTENT_TYPE as CT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from lxml import etree

    from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

    picture = tmp_path / "note.png"
    Image.new("RGB", (2, 3)).save(picture)
    doc = Document()
    marker = OxmlElement(f"w:{kind}Reference")
    marker.set(qn("w:id"), "5")
    doc.add_paragraph("Body").add_run()._r.append(marker)
    notes = OxmlElement(f"w:{kind}s")
    note = etree.SubElement(notes, qn(f"w:{kind}"))
    note.set(qn("w:id"), "5")
    para = doc.add_paragraph("before")
    para.add_run().add_picture(str(picture))
    para.add_run("after")
    [blip] = para._p.xpath(".//a:blip")
    image = doc.part.related_parts[blip.get(qn("r:embed"))]
    blip.set(qn("r:embed"), "rIdNote")
    note.append(para._p)
    part = Part(
        PackURI("/word/owned-notes.xml"),
        CT.WML_FOOTNOTES if kind == "footnote" else CT.WML_ENDNOTES,
        etree.tostring(notes),
        doc.part.package,
    )
    part.load_rel(RT.IMAGE, image, "rIdNote")
    if not zip_only:
        doc.part.relate_to(part, RT.FOOTNOTES if kind == "footnote" else RT.ENDNOTES)
    source = tmp_path / "note.docx"
    doc.save(str(source))
    if zip_only:
        with ZipFile(source, "a") as package:
            package.writestr(f"word/{kind}s.xml", part.blob)
    monkeypatch.setattr(ocr, "run_ocr_outcome", lambda *a, **kw: ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="inside"))
    result = DocumentPlugin().convert(
        _context(
            tmp_path,
            source,
            request_id=kind,
            config={},
            options={"to_md_keep_images": True, "to_md_enable_ocr": True, "ocr_placement": "main_md"},
        )
    )
    output = _markdown_from_result(result)
    if zip_only:
        [loss] = [d for d in result.diagnostics if d.code == "DOCX-NOTE-IMAGE-UNSUPPORTED"]
        assert f"word/{kind}s.xml" in loss.location and "beforeafter" in output
        assert not any(a.kind == "image" for a in result.artifacts)
        return
    [resource] = [a for a in result.artifacts if a.kind == "image"]
    assert (
        output.index(": before")
        < output.index(resource.suggested_name)
        < output.index("after")
        < output.index("    > inside")
    )
    assert output.count("inside") == 1


def test_table_cell_keeps_readable_list_and_quote_markers_and_reports_layout(tmp_path):
    from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

    doc = Document()
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    cell.add_paragraph("first", "List Number")
    cell.add_paragraph("second", "List Number")
    cell.add_paragraph("quote", "Quote")
    cell.add_table(rows=1, cols=1).cell(0, 0).text = "nested"
    source = tmp_path / "table.docx"
    doc.save(str(source))
    result = DocumentPlugin().convert(_context(tmp_path, source, request_id="table", config={}, options={}))
    output = _markdown_from_result(result)
    assert "1. first<br>2. second<br>> quote<br>" in output and "nested" in output
    [loss] = [d for d in result.diagnostics if d.code == "DOCX-CELL-BLOCK-LAYOUT"]
    assert "document.xml" in loss.location and "w:tc" in loss.location


@pytest.mark.parametrize(
    ("template", "expected"),
    [
        ("%1.", ("1. before", "2. first", "3. second", "4. after")),
        ("Section %1)", ("Section I) before", "Section II) first", "Section III) second", "Section IV) after")),
        ("", ("before", "first", "second", "after")),
    ],
)
def test_cell_numbers_share_body_sequence_and_effective_template(tmp_path, template, expected):
    doc = Document()
    numbering = doc.part.numbering_part.element
    [concrete] = [node for node in numbering.findall(qn("w:num")) if node.get(qn("w:numId")) == "5"]
    override = OxmlElement("w:lvlOverride")
    override.set(qn("w:ilvl"), "0")
    level = OxmlElement("w:lvl")
    level.set(qn("w:ilvl"), "0")
    for tag, value in (
        ("numFmt", "upperRoman" if template.startswith("Section") else "decimal"),
        ("lvlText", template),
    ):
        node = OxmlElement(f"w:{tag}")
        node.set(qn("w:val"), value)
        level.append(node)
    override.append(level)
    concrete.append(override)
    before = doc.add_paragraph("before")
    table = doc.add_table(rows=2, cols=1)
    for index, text in enumerate(("first", "second")):
        table.cell(index, 0).text = text
    after = doc.add_paragraph("after")
    for para in (before, table.cell(0, 0).paragraphs[0], table.cell(1, 0).paragraphs[0], after):
        _inject_numpr(para, num_id="5")
    output = _convert_document_fixture_to_markdown(tmp_path, doc, request_id="cell-number")
    lines = [
        line.strip(" |")
        for line in output.splitlines()
        if any(word in line for word in ("before", "first", "second", "after"))
    ]
    assert lines == list(expected)


@pytest.mark.parametrize("structural", [False, True])
def test_cell_numbers_count_merged_anchor_once_across_nested_and_separate_tables(tmp_path, structural):
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    merged = table.cell(0, 0).merge(table.cell(1, 1))
    merged.text = "merged"
    merged.paragraphs[0].style = "List Number"
    nested = merged.add_table(rows=1, cols=1).cell(0, 0)
    nested.text = "nested"
    _inject_numpr(nested.paragraphs[0], num_id="5")
    merged.add_paragraph("continued", "List Number")
    other = doc.add_table(rows=1, cols=1).cell(0, 0)
    other.text = "another"
    _inject_numpr(other.paragraphs[0], num_id="5")
    _inject_numpr(doc.add_paragraph("tail"), num_id="5")
    output = _convert_document_fixture_to_markdown(
        tmp_path,
        doc,
        request_id="shared-list",
        options={"markdown_extensions": {"output": {"structural_tables": structural}}},
    )
    for marker in ("1. merged", "2. nested", "3. continued"):
        assert output.count(marker) == (1 if structural else 4)
    assert "4. another" in output and "5. tail" in output
