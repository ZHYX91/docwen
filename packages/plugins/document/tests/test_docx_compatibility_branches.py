"""Check Word compatibility branches before projecting text, images and OCR."""

from __future__ import annotations

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

from docwen_core.models.semantic_document import (
    SemanticDocxSource,
    SemanticImage,
    SemanticTable,
    SemanticText,
    index_semantic_document,
)
from docwen_core.text import ocr

from ._to_markdown_standard_parity_support import _convert_document_fixture_to_markdown

pytestmark = pytest.mark.unit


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
