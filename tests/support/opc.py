"""Real Office packages with relationship spelling and graph witnesses."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from PIL import Image

RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
ALIAS_ID = "rIdOpcCaseAlias"
CYCLE_ID = "rIdOpcCaseCycle"
EXTERNAL_ID = "rIdOpcExternal"
EXTERNAL_TARGET = "HTTPS://Example.invalid/A%2FB/Doc?Case=Keep#Frag"
_SWAP = str.maketrans(
    "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz", "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ"
)


def witness_png() -> bytes:
    stream = BytesIO()
    Image.new("RGB", (23, 17), (16, 96, 224)).save(stream, format="PNG")
    return stream.getvalue()


def create_office_package(path: Path, kind: str) -> None:
    if kind == "docx":
        from docx import Document

        document = Document()
        document.add_heading("OPC TITLE WITNESS", 0)
        paragraph = document.add_paragraph("OPC BODY WITNESS １")
        document.add_comment(paragraph.runs, text="EXISTING COMMENT WITNESS", author="Before")
        document.add_picture(BytesIO(witness_png()))
        document.sections[0].header.paragraphs[0].text = "HEADER WITNESS"
        document.sections[0].footer.paragraphs[0].text = "FOOTER WITNESS"
        document.save(path)
    else:
        from pptx import Presentation
        from pptx.util import Inches

        presentation = Presentation()
        for index in (1, 2):
            slide = presentation.slides.add_slide(presentation.slide_layouts[0])
            slide.shapes.title.text = f"OPC SLIDE {index} WITNESS"
            slide.shapes.add_picture(BytesIO(witness_png()), Inches(1), Inches(2))
        presentation.save(path)


def vary_relationship_case(
    path: Path, *, graph_witnesses: bool = False, root_only: bool = False, physical_case: bool = False
) -> None:
    with ZipFile(path) as package:
        parts = {item.filename: package.read(item) for item in package.infolist()}
    for name, payload in tuple(parts.items()):
        if not name.endswith(".rels"):
            continue
        if root_only and name != "_rels/.rels":
            continue
        root = etree.fromstring(payload)
        for relation in root:
            if relation.get("TargetMode", "Internal") == "Internal":
                relation.set("Target", relation.get("Target", "").translate(_SWAP))
        if graph_witnesses and name == "_rels/.rels":
            office = next(item for item in root if item.get("Type", "").endswith("/officeDocument"))
            etree.SubElement(
                root,
                f"{{{RELS_NS}}}Relationship",
                Id=ALIAS_ID,
                Type="urn:docwen:test:alias",
                Target=office.get("Target", "").translate(_SWAP),
            )
            etree.SubElement(
                root,
                f"{{{RELS_NS}}}Relationship",
                Id=EXTERNAL_ID,
                Type="urn:docwen:test:external",
                TargetMode="External",
                Target=EXTERNAL_TARGET,
            )
        if graph_witnesses and name in {"word/_rels/document.xml.rels", "ppt/_rels/presentation.xml.rels"}:
            target = "document.xml" if name.startswith("word/") else "presentation.xml"
            etree.SubElement(
                root,
                f"{{{RELS_NS}}}Relationship",
                Id=CYCLE_ID,
                Type="urn:docwen:test:cycle",
                Target=target.translate(_SWAP),
            )
        parts[name] = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
    with ZipFile(path, "w", ZIP_DEFLATED) as package:
        for name, payload in parts.items():
            package.writestr(name.translate(_SWAP) if physical_case else name, payload)


def add_unprojected_alias(path: Path, *, unknown_mode: bool, varied_case: bool) -> None:
    """Add an alias whose mode or URI must not gain the adapter's case repair."""
    with ZipFile(path) as package:
        parts = {item.filename: package.read(item) for item in package.infolist()}
    root = etree.fromstring(parts["_rels/.rels"])
    office = next(item for item in root if item.get("Type", "").endswith("/officeDocument"))
    target = office.get("Target", "")
    if varied_case:
        target = target.translate(_SWAP)
    if not unknown_mode:
        target = "../" + target
    etree.SubElement(
        root,
        f"{{{RELS_NS}}}Relationship",
        Id=ALIAS_ID,
        Type="urn:docwen:test:alias",
        TargetMode="internal" if unknown_mode else "Internal",
        Target=target,
    )
    parts["_rels/.rels"] = etree.tostring(root)
    with ZipFile(path, "w", ZIP_DEFLATED) as package:
        for name, payload in parts.items():
            package.writestr(name, payload)
