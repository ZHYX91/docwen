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
from docwen_plugin_document.to_markdown.content_tree import DocxContent

from ._to_markdown_standard_parity_support import _convert_document_fixture_to_markdown, _inject_numpr

pytestmark = pytest.mark.unit


@pytest.fixture
def trees(monkeypatch):
    original = DocxContent.read
    results = []

    def read(self, elements):
        document = original(self, elements)
        results.append(document)
        return document

    monkeypatch.setattr(DocxContent, "read", read)
    return results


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


def test_alternate_picture_selects_one_source_even_when_references_are_hidden(tmp_path, monkeypatch, trees):
    from copy import deepcopy

    from lxml import etree

    picture = tmp_path / "sample.png"
    Image.new("RGB", (3, 3)).save(picture)
    doc = Document()
    para = doc.add_paragraph("choice")
    run = para.add_run()
    run.add_picture(str(picture))
    [drawing] = run._r.xpath("./w:drawing")
    mc = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
    alternate = etree.Element(mc + "AlternateContent")
    selected = etree.SubElement(alternate, mc + "Choice")
    selected.set("Requires", "wp")
    selected.append(drawing)
    etree.SubElement(alternate, mc + "Fallback").append(deepcopy(drawing))
    run._r.append(alternate)
    monkeypatch.setattr(ocr, "run_ocr_outcome", lambda *a, **kw: ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="single"))
    output = _convert_document_fixture_to_markdown(
        tmp_path,
        doc,
        request_id="choice",
        options={"to_md_keep_images": False, "to_md_enable_ocr": True, "ocr_placement": "main_md"},
    )
    assert output.count("single") == 1
    assert len([n for n in index_semantic_document(trees[0]).nodes if isinstance(n, SemanticImage)]) == 1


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


@pytest.mark.parametrize("cell", [False, True])
@pytest.mark.parametrize("selected", ["choice", "fallback", "none"])
def test_block_alternate_selects_one_native_occurrence_before_ocr(tmp_path, monkeypatch, trees, cell, selected):
    from lxml import etree

    from docwen_core.docx_parsing.xml_ns import NS_MC

    from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

    picture = tmp_path / "icon.png"
    Image.new("RGB", (3, 3)).save(picture)
    doc = Document()
    host = doc.add_table(rows=1, cols=1).cell(0, 0) if cell else doc
    start = host.add_paragraph("start")
    alternate = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC, "other": "urn:unsupported"})
    start._p.addnext(alternate)
    unsupported = etree.SubElement(alternate, f"{{{NS_MC}}}Choice", Requires="other")
    unsupported.append(host.add_paragraph("unavailable")._p)
    choice = etree.SubElement(alternate, f"{{{NS_MC}}}Choice", Requires="w14")
    fallback = etree.SubElement(alternate, f"{{{NS_MC}}}Fallback")
    for branch, label in ((choice, "choice"), (fallback, "fallback")):
        if selected == "none" or (selected == "fallback" and branch is choice):
            etree.SubElement(branch, qn("w:altChunk"))
            continue
        wrapper = etree.SubElement(branch, qn("w:sdt"))
        content = etree.SubElement(wrapper, qn("w:sdtContent"))
        para = host.add_paragraph(label)
        para.add_run().add_picture(str(picture))
        if label != selected:
            para._p.xpath(".//a:blip")[0].set(qn("r:embed"), "rIdNotPresent")
        content.append(para._p)
    host.add_paragraph("end")
    source = tmp_path / "alternate.docx"
    doc.save(str(source))
    calls = []

    def recognize(*args, **kwargs):
        calls.append(1)
        return ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="recognized")

    monkeypatch.setattr(ocr, "run_ocr_outcome", recognize)
    result = DocumentPlugin().convert(
        _context(
            tmp_path,
            source,
            request_id="block",
            config={},
            options={"to_md_keep_images": True, "to_md_enable_ocr": True, "ocr_placement": "main_md"},
        )
    )
    output = _markdown_from_result(result)
    nodes = [item for item in index_semantic_document(trees[0]).nodes if isinstance(item, SemanticImage)]
    diagnostics = [item for item in result.diagnostics if item.code == "DOCX-BLOCK-ALTERNATE-UNSUPPORTED"]
    assert output.index("start") < output.index("end") and "unavailable" not in output
    if selected == "none":
        [loss] = diagnostics
        assert "/word/document.xml" in loss.location and "AlternateContent" in loss.location
        assert ("w:tc" in loss.location) == cell
        assert not nodes and not calls
        return
    assert not diagnostics
    assert output.index("start") < output.index(selected) < output.index("end")
    assert output.count("choice") + output.count("fallback") == 1
    [image] = nodes
    assert calls == [1] and output.count("recognized") == 1
    assert image.resource_id and output.count(image.resource_id) == 1
    assert isinstance(image.source, SemanticDocxSource)
    native = Document(str(source)).element
    for index in image.source.path:
        native = native[index]
    assert native.tag == qn("a:blip") and native.get(qn("r:embed")) == image.source.relationship_id
    assert next(native.iterancestors(f"{{{NS_MC}}}{selected.title()}")) is not None


@pytest.mark.parametrize("story", ["header", "footer", "footnote", "endnote"])
def test_block_alternate_in_secondary_story_ignores_discarded_branch(tmp_path, story):
    from docx.opc.constants import CONTENT_TYPE as CT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    from lxml import etree

    from docwen_core.docx_parsing.xml_ns import NS_MC, NS_WPS

    doc = Document()
    para = doc.add_paragraph("Body")
    page = story in {"header", "footer"}
    if page:
        root = getattr(doc.sections[0], story)._element
    else:
        marker = OxmlElement(f"w:{story}Reference")
        marker.set(qn("w:id"), "5")
        para.add_run()._r.append(marker)
        notes = OxmlElement(f"w:{story}s")
        root = etree.SubElement(notes, qn(f"w:{story}"))
        root.set(qn("w:id"), "5")
    alternate = etree.SubElement(root, f"{{{NS_MC}}}AlternateContent")
    for branch_type, text in (("Choice", "preferred"), ("Fallback", "discarded")):
        branch = etree.SubElement(alternate, f"{{{NS_MC}}}{branch_type}")
        if branch_type == "Choice":
            branch.set("Requires", "w")
        if page:
            anchor = etree.SubElement(branch, qn("w:p"))
            run = etree.SubElement(anchor, qn("w:r"))
            shape = etree.SubElement(run, f"{{{NS_WPS}}}txbx")
            branch = etree.SubElement(shape, qn("w:txbxContent"))
        branch.append(doc.add_paragraph(text)._p)
    if not page:
        note_root = root.getparent()
        assert note_root is not None
        part = Part(
            PackURI(f"/word/{story}s.xml"),
            CT.WML_FOOTNOTES if story == "footnote" else CT.WML_ENDNOTES,
            etree.tostring(note_root),
            doc.part.package,
        )
        doc.part.relate_to(part, RT.FOOTNOTES if story == "footnote" else RT.ENDNOTES)
    output = _convert_document_fixture_to_markdown(tmp_path, doc, request_id=story)
    assert output.count("preferred") == 1 and "discarded" not in output


@pytest.mark.parametrize("carrier", ["paragraph", "run"])
@pytest.mark.parametrize("selected", ["choice", "fallback", "none"])
@pytest.mark.parametrize("keep", [True, False])
def test_inline_alternate_is_selected_before_text_images_and_ocr(tmp_path, monkeypatch, trees, carrier, selected, keep):
    from copy import deepcopy

    from lxml import etree

    from docwen_core.docx_parsing.xml_ns import NS_MC
    from docwen_plugin_document.to_markdown.content_tree import visible_pictures

    from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

    doc = Document()
    pic = tmp_path / "native.png"
    Image.new("RGB", (3, 3)).save(pic)
    para = doc.add_paragraph("before ")
    run = para.add_run()
    run.add_picture(str(pic))
    [drawing] = run._r.xpath("./w:drawing")
    run._r.remove(drawing)
    [blip] = list(visible_pictures(drawing))
    rid = blip.get(qn("r:embed"))
    alternate = etree.SubElement(
        para._p if carrier == "paragraph" else run._r,
        f"{{{NS_MC}}}AlternateContent",
        nsmap={"mc": NS_MC, "other": "urn:unsupported"},
    )
    for label in ("choice", "fallback"):
        if label == "fallback" and selected == "none":
            continue
        branch = etree.SubElement(alternate, f"{{{NS_MC}}}{label.title()}")
        if label == "choice":
            branch.set("Requires", "w14" if selected == label else "w14 other")
        receiver = etree.SubElement(branch, qn("w:r")) if carrier == "paragraph" else branch
        etree.SubElement(receiver, qn("w:t")).text = label
        image = deepcopy(drawing)
        if selected != label:
            [bad] = list(visible_pictures(image))
            bad.set(qn("r:embed"), "rIdMissing")
        receiver.append(image)
    para.add_run(" after")
    assert [item.get(qn("r:embed")) for item in visible_pictures(alternate)] == ([] if selected == "none" else [rid])
    source = tmp_path / "inline.docx"
    doc.save(str(source))
    calls = []

    def recognize(*args, **kwargs):
        calls.append(1)
        return ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="recognized")

    monkeypatch.setattr(ocr, "run_ocr_outcome", recognize)
    result = DocumentPlugin().convert(
        _context(
            tmp_path,
            source,
            request_id="branch",
            config={},
            options={"to_md_keep_images": keep, "to_md_enable_ocr": True, "ocr_placement": "main_md"},
        )
    )
    output = _markdown_from_result(result)
    tree = index_semantic_document(trees[0])
    nodes = [item for item in tree.nodes if isinstance(item, SemanticImage)]
    text = "".join(item.value for item in tree.nodes if isinstance(item, SemanticText))
    assert "before" in output and "after" in output
    for label in ("choice", "fallback"):
        assert (label in text) == (label in output) == (label == selected)
    if selected == "none":
        assert not nodes and not calls
        [loss] = [item for item in result.diagnostics if item.code == "DOCX-INLINE-ALTERNATE-UNSUPPORTED"]
        assert "AlternateContent" in loss.location
        return
    [node] = nodes
    assert isinstance(node.source, SemanticDocxSource) and node.source.relationship_id == rid
    assert calls == [1] and output.count("recognized") == 1
    assert len([a for a in result.artifacts if a.kind == "image"]) == int(keep)


@pytest.mark.parametrize("carrier", ["paragraph", "run"])
def test_omitted_image_choice_never_substitutes_fallback_prose(tmp_path, trees, carrier):
    from lxml import etree

    from docwen_core.docx_parsing.xml_ns import NS_MC

    png = tmp_path / "badge.png"
    Image.new("RGB", (2, 3)).save(png)
    doc = Document()
    para = doc.add_paragraph("visible")
    run = para.add_run()
    run.add_picture(str(png))
    [drawing] = run._r.xpath("./w:drawing")
    parent = para._p if carrier == "paragraph" else run._r
    alternate = etree.SubElement(parent, f"{{{NS_MC}}}AlternateContent")
    choice = etree.SubElement(alternate, f"{{{NS_MC}}}Choice", Requires="wp")
    fallback = etree.SubElement(alternate, f"{{{NS_MC}}}Fallback")
    if carrier == "paragraph":
        choice = etree.SubElement(choice, qn("w:r"))
        fallback = etree.SubElement(fallback, qn("w:r"))
    choice.append(drawing)
    etree.SubElement(fallback, qn("w:t")).text = "discarded"
    output = _convert_document_fixture_to_markdown(
        tmp_path, doc, request_id="omit", options={"to_md_keep_images": False, "to_md_enable_ocr": False}
    )
    nodes = index_semantic_document(trees[0]).nodes
    assert len([item for item in nodes if isinstance(item, SemanticImage)]) == 1
    assert "visible" in output and "discarded" not in output
    assert not any(isinstance(item, SemanticText) and "discarded" in item.value for item in nodes)


@pytest.mark.parametrize("kind", ["row", "cell"])
@pytest.mark.parametrize("selected", ["choice", "fallback", "none"])
def test_table_alternate_owns_image_once_at_original_coordinates(tmp_path, monkeypatch, trees, kind, selected):
    from copy import deepcopy

    from lxml import etree

    from docwen_core.docx_parsing.xml_ns import NS_MC

    from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

    png = tmp_path / "sample.png"
    Image.new("RGB", (2, 3)).save(png)
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "first"
    table.cell(0, 1).text = "next"
    table.cell(1, 1).text = "last"
    cell = table.cell(1, 0)
    para = cell.paragraphs[0]
    para.add_run("chosen").add_picture(str(png))
    item = table.rows[1]._tr if kind == "row" else cell._tc
    alt = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC, "other": "urn:unsupported"})
    item.addprevious(alt)
    choice = etree.SubElement(alt, f"{{{NS_MC}}}Choice", Requires="w14" if selected == "choice" else "other")
    choice.append(item)
    if selected != "none":
        fallback = etree.SubElement(alt, f"{{{NS_MC}}}Fallback")
        fallback.append(deepcopy(item))
        rejected = choice if selected == "fallback" else fallback
        next(rejected.iter(qn("a:blip"))).set(qn("r:embed"), "rIdMissing")
    path = tmp_path / "table-alternate.docx"
    doc.save(str(path))
    calls = []

    def recognize(*args, **kwargs):
        calls.append(1)
        return ocr.OcrOutcome(ocr.OcrStatus.SUCCESS, text="recognized")

    monkeypatch.setattr(ocr, "run_ocr_outcome", recognize)
    result = DocumentPlugin().convert(
        _context(
            tmp_path,
            path,
            request_id="table-alt",
            config={},
            options={"to_md_keep_images": True, "to_md_enable_ocr": True, "ocr_placement": "main_md"},
        )
    )
    if selected == "none":
        assert not result.success and not result.artifacts and not calls
        [loss] = [d for d in result.diagnostics if d.code == "DOCX-TABLE-ALTERNATE-UNSUPPORTED"]
        assert "AlternateContent" in loss.location and "w:tbl" in loss.location
        return
    output = _markdown_from_result(result)
    [block] = trees[0].blocks
    assert isinstance(block, SemanticTable) and (block.row_count, block.column_count) == (2, 2)
    [image] = [node for node in index_semantic_document(trees[0]).nodes if isinstance(node, SemanticImage)]
    assert isinstance(image.source, SemanticDocxSource)
    assert calls == [1] and output.count("recognized") == output.count("chosen") == 1
    assert image.resource_id and output.count(image.resource_id) == 1
    assert output.index("chosen") < output.index("last") < output.index("R2C1")
    node = Document(str(path)).element
    for position in image.source.path:
        node = node[position]
    assert next(node.iterancestors(f"{{{NS_MC}}}{selected.title()}")) is not None
