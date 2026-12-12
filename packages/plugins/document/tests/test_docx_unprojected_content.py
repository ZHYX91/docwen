"""Selected unsupported Word payloads produce one part-local loss, never an extracted object."""

from copy import deepcopy
from io import BytesIO

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree
from PIL import Image

from docwen_core.docx_parsing.xml_ns import NS_MC, NS_V
from docwen_core.text import ocr
from docwen_plugin_document.to_markdown.content_tree import visible_pictures

from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

pytestmark = pytest.mark.unit


def _alternate(children, selected):
    alt = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC, "other": "urn:unsupported"})
    for kind in ("Choice", "Fallback"):
        branch = etree.SubElement(alt, f"{{{NS_MC}}}{kind}")
        if kind == "Choice":
            branch.set("Requires", "w" if selected == "Choice" else "other")
        for child in children:
            branch.append(deepcopy(child))
    return alt


def _payload(doc):
    preview = BytesIO()
    Image.new("RGB", (3, 3), "green").save(preview, format="PNG")
    rid, _ = doc.part.get_or_add_image(preview)
    obj = OxmlElement("w:object")
    shape = etree.SubElement(obj, f"{{{NS_V}}}shape")
    etree.SubElement(shape, f"{{{NS_V}}}imagedata").set(qn("r:id"), rid)
    payload = Part(PackURI("/word/embeddings/example.bin"), "application/octet-stream", b"opaque", doc.part.package)
    ole = etree.SubElement(obj, "{urn:schemas-microsoft-com:office:office}OLEObject")
    ole.set(qn("r:id"), doc.part.relate_to(payload, RT.OLE_OBJECT))
    symbol = OxmlElement("w:sym")
    symbol.set(qn("w:font"), "Wingdings")
    symbol.set(qn("w:char"), "F0FE")
    return obj, symbol


@pytest.mark.parametrize("cell", [False, True])
@pytest.mark.parametrize("selected", [None, "Choice", "Fallback"])
def test_selected_content_loss_has_part_path_without_loading_object(tmp_path, monkeypatch, cell, selected):
    doc = Document()
    host = doc.add_table(rows=1, cols=1).cell(0, 0) if cell else doc
    before = host.add_paragraph("Before")
    chunk = OxmlElement("w:altChunk")
    html = Part(PackURI("/word/import.html"), "text/html", b"<b>NeverImport</b>", doc.part.package)
    chunk.set(qn("r:id"), doc.part.relate_to(html, RT.A_F_CHUNK))
    para = host.add_paragraph("Middle")
    run = para.add_run()
    obj, symbol = _payload(doc)
    if selected:
        label = OxmlElement("w:t")
        label.text = "Visible"
        run._r.append(_alternate([obj, symbol, label], selected))
    else:
        run._r.extend([obj, symbol])
    hidden = para.add_run()
    hidden.font.hidden = True
    hidden._r.extend([deepcopy(obj), deepcopy(symbol)])
    for tag in ("del", "moveFrom"):
        wrapper = etree.SubElement(para._p, qn(f"w:{tag}"))
        etree.SubElement(wrapper, qn("w:r")).extend([deepcopy(obj), deepcopy(symbol)])
    if selected:
        alternate = _alternate([chunk, para._p], selected)
        parent = para._p.getparent()
        assert parent is not None
        parent.remove(para._p)
        before._p.addnext(alternate)
    else:
        before._p.addnext(chunk)
    host.add_paragraph("After")
    path = tmp_path / "object.docx"
    doc.save(str(path))
    original = Part.blob

    def guarded_blob(part):
        if str(part.partname) in {"/word/import.html", "/word/embeddings/example.bin"}:
            pytest.fail("unsupported content was opened")
        return original.__get__(part)

    monkeypatch.setattr(Part, "blob", property(guarded_blob))
    monkeypatch.setattr(ocr, "run_ocr_outcome", lambda *a, **kw: pytest.fail("object preview reached OCR"))
    result = DocumentPlugin().convert(
        _context(
            tmp_path,
            path,
            request_id="object",
            config={},
            options={"to_md_enable_ocr": True, "to_md_keep_images": True},
        )
    )
    text = _markdown_from_result(result)
    assert text.index("Before") < text.index("Middle") < text.index("After")
    assert "NeverImport" not in text and len(result.artifacts) == 1
    codes = {
        "DOCX-ALTCHUNK-UNSUPPORTED": "altChunk",
        "DOCX-OBJECT-UNSUPPORTED": "object",
        "DOCX-SYMBOL-UNSUPPORTED": "sym",
    }
    losses = [item for item in result.diagnostics if item.code in codes]
    assert sorted(item.code for item in losses) == sorted(codes)
    for item in losses:
        assert item.level == "warning" and item.location.startswith("/word/document.xml:")
        assert item.location.endswith("/w:" + codes[item.code])
        assert ("w:tc/" in item.location) == cell
        if selected:
            assert selected in item.location
            assert ("Fallback" if selected == "Choice" else "Choice") not in item.location
    assert not list(visible_pictures(run._r))


@pytest.mark.parametrize("story", ["textbox", "footnote", "endnote"])
def test_secondary_story_losses_only_follow_visible_selected_nodes(tmp_path, story):
    from docx.opc.constants import CONTENT_TYPE as CT

    doc = Document()
    anchor = doc.add_paragraph("Body")
    paragraph = doc.add_paragraph("Selected")
    obj, symbol = _payload(doc)
    label = OxmlElement("w:t")
    label.text = " and visible"
    paragraph.add_run()._r.append(_alternate([obj, symbol, label], "Fallback"))
    hidden = paragraph.add_run()
    hidden.font.hidden = True
    hidden._r.extend([deepcopy(obj), deepcopy(symbol)])
    blocks = _alternate([OxmlElement("w:altChunk"), paragraph._p], "Choice")
    parent = paragraph._p.getparent()
    assert parent is not None
    parent.remove(paragraph._p)
    if story == "textbox":
        drawing = etree.SubElement(anchor.add_run()._r, qn("w:drawing"))
        etree.SubElement(drawing, qn("w:txbxContent")).append(blocks)
        part = "word/document.xml"
        expected = ["DOCX-TEXTBOX-UNSUPPORTED"] * 3
    else:
        marker = OxmlElement(f"w:{story}Reference")
        marker.set(qn("w:id"), "5")
        anchor.add_run()._r.append(marker)
        notes = OxmlElement(f"w:{story}s")
        note = etree.SubElement(notes, qn(f"w:{story}"))
        note.set(qn("w:id"), "5")
        note.append(blocks)
        part = f"word/{story}s.xml"
        owned = Part(
            PackURI("/" + part),
            CT.WML_FOOTNOTES if story == "footnote" else CT.WML_ENDNOTES,
            etree.tostring(notes),
            doc.part.package,
        )
        doc.part.relate_to(owned, RT.FOOTNOTES if story == "footnote" else RT.ENDNOTES)
        expected = ["DOCX-ALTCHUNK-UNSUPPORTED", "DOCX-NOTE-OBJECT-UNSUPPORTED", "DOCX-SYMBOL-UNSUPPORTED"]
    path = tmp_path / "story.docx"
    doc.save(str(path))
    result = DocumentPlugin().convert(_context(tmp_path, path, request_id=story, config={}))
    assert "Selected and visible" in _markdown_from_result(result)
    losses = [item for item in result.diagnostics if item.code.endswith("-UNSUPPORTED")]
    assert sorted(item.code for item in losses) == expected
    assert {item.location.rsplit("/", 1)[-1] for item in losses} == {"w:object", "w:sym", "w:altChunk"}
    for item in losses:
        assert part + ":" in item.location and "/mc:Choice/" in item.location
        if not item.location.endswith("altChunk"):
            assert "/mc:Fallback/" in item.location


def test_object_preview_is_not_a_supported_choice_over_visible_fallback(tmp_path):
    doc = Document()
    run = doc.add_paragraph("Before ").add_run()
    obj, _ = _payload(doc)
    alternate = etree.SubElement(run._r, f"{{{NS_MC}}}AlternateContent")
    etree.SubElement(alternate, f"{{{NS_MC}}}Choice", Requires="w").append(obj)
    fallback = etree.SubElement(alternate, f"{{{NS_MC}}}Fallback")
    etree.SubElement(fallback, qn("w:t")).text = "Fallback"
    path = tmp_path / "fallback.docx"
    doc.save(str(path))
    result = DocumentPlugin().convert(_context(tmp_path, path, request_id="fallback", config={}))
    assert "Before Fallback" in _markdown_from_result(result)
    assert not any(item.code.endswith("-UNSUPPORTED") for item in result.diagnostics)
    assert not list(visible_pictures(run._r))
