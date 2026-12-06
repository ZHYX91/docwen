"""OPC part identity is ASCII case-insensitive, unlike other ZIP formats."""

from __future__ import annotations

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import fitz
import pytest
from tests.support.xps import create_image_xps, create_minimal_xps, vary_xps_part_case

from docwen_core.detection import detect_content_format
from docwen_core.detection._sniffing import _opc_part_index, _zip_part_index
from docwen_core.models.file_inspection import StructureStatus

from ._detection_support import _ooxml_entries, _write_zip_entries

pytestmark = pytest.mark.contract


def _rewrite(path: Path, entries: dict[str, bytes]) -> None:
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, body in entries.items():
            archive.writestr(name, body)


@pytest.mark.parametrize("changed", ["target", "member", "relationships"])
def test_xps_start_part_uses_ascii_equivalence(tmp_path: Path, changed: str) -> None:
    path = tmp_path / "case.xps"
    create_minimal_xps(path, sequence_part="Payload/Root.sequence")
    with ZipFile(path) as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}
    if changed == "target":
        entries["_rels/.rels"] = entries["_rels/.rels"].replace(b"/Payload/Root.sequence", b"/PAYLOAD/ROOT.SEQUENCE")
    else:
        member = "Payload/Root.sequence" if changed == "member" else "_rels/.rels"
        entries[member.upper()] = entries.pop(member)
    _rewrite(path, entries)
    with fitz.open(path) as document:
        assert len(document) == 2
        assert document[0].get_pixmap().samples != document[1].get_pixmap().samples
    detection = detect_content_format(str(path))
    assert detection.format == "xps"
    assert detection.structure_status is StructureStatus.VALID


def test_xps_case_changes_preserve_document_page_and_image_chain(tmp_path: Path) -> None:
    path = tmp_path / "images.xps"
    create_image_xps(path)
    with fitz.open(path) as document:
        expected = [page.get_pixmap().samples for page in document]
    vary_xps_part_case(path)
    with fitz.open(path) as document:
        assert [page.get_pixmap().samples for page in document] == expected
    detection = detect_content_format(str(path))
    assert detection.format == "xps"
    assert detection.structure_status is StructureStatus.VALID


@pytest.mark.parametrize("file_format", ["docx", "xlsx", "pptx"])
@pytest.mark.parametrize("changed", ["target", "member"])
def test_office_document_part_uses_same_opc_identity(tmp_path: Path, file_format: str, changed: str) -> None:
    entries = _ooxml_entries(file_format)
    main_part = next(name for name in entries if name not in {"[Content_Types].xml", "_rels/.rels"})
    if changed == "target":
        entries["_rels/.rels"] = entries["_rels/.rels"].replace(main_part, main_part.upper())
    else:
        entries[main_part.upper()] = entries.pop(main_part)
    path = tmp_path / f"case.{file_format}"
    _write_zip_entries(str(path), entries)
    detection = detect_content_format(str(path))
    assert detection.format == file_format
    assert detection.structure_status is StructureStatus.VALID


@pytest.mark.parametrize("file_format", ["xps", "docx"])
@pytest.mark.parametrize("part", ["start", "relationships", "content-types", "resource"])
def test_opc_case_aliases_are_rejected_even_outside_required_parts(tmp_path: Path, file_format: str, part: str) -> None:
    path = tmp_path / f"duplicate.{file_format}"
    if file_format == "xps":
        create_minimal_xps(path)
        start_part = "FixedDocumentSequence.fdseq"
    else:
        _write_zip_entries(str(path), _ooxml_entries(file_format))
        start_part = "word/document.xml"
    name = {
        "start": start_part,
        "relationships": "_rels/.rels",
        "content-types": "[Content_Types].xml",
        "resource": "Resources/picture.bin",
    }[part]
    with ZipFile(path, "a") as archive:
        if part == "resource":
            archive.writestr(name, b"first")
        archive.writestr(name.upper(), b"conflicting payload")
    detection = detect_content_format(str(path))
    assert detection.structure_status is StructureStatus.INVALID
    assert detection.detail_code == "FILE_CONTAINER_INVALID"
    assert "duplicate" in detection.detail_message


def test_many_opc_aliases_keep_bounded_ambiguity_evidence(tmp_path: Path) -> None:
    path = tmp_path / "many-aliases.xps"
    create_minimal_xps(path)
    with ZipFile(path, "a") as archive:
        for bits in range(4096):
            name = "".join(
                character.upper() if bits & (1 << position) else character
                for position, character in enumerate("abcdefghijkl")
            )
            archive.writestr(f"Resources/{name}.bin", b"payload")
    with ZipFile(path) as archive:
        # The admission boundary needs enough evidence to reject ambiguity,
        # without retaining/copying an ever-growing canonical alias bucket.
        entries = _opc_part_index(_zip_part_index(archive))["resources/abcdefghijkl.bin"]
        assert len(entries) == 2
        assert entries[0].filename != entries[1].filename
    detection = detect_content_format(str(path))
    assert detection.structure_status is StructureStatus.INVALID
    assert "duplicate OPC part" in detection.detail_message


@pytest.mark.parametrize("target", ["Payload/Roo\u212a.sequence", "Payload/Root%2Esequence"])
def test_opc_identity_does_not_fold_unicode_or_decode_uri_escapes(tmp_path: Path, target: str) -> None:
    path = tmp_path / "non-ascii-equivalence.xps"
    part = "Payload/rook.sequence" if "\u212a" in target else "Payload/Root.sequence"
    create_minimal_xps(path, sequence_part=part)
    with ZipFile(path) as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}
    entries["_rels/.rels"] = entries["_rels/.rels"].replace(part.encode(), target.encode())
    _rewrite(path, entries)
    assert detect_content_format(str(path)).structure_status is StructureStatus.INVALID


@pytest.mark.parametrize("file_format", ["epub", "ofd"])
@pytest.mark.parametrize("exact_reference", [True, False])
def test_non_opc_keeps_case_sensitive_part_references(tmp_path: Path, file_format: str, exact_reference: bool) -> None:
    path = tmp_path / f"case.{file_format}"
    if file_format == "epub":
        target = "EPUB/package.opf" if exact_reference else "EPUB/PACKAGE.OPF"
        entries = {
            "mimetype": "application/epub+zip",
            "META-INF/container.xml": f'<container><rootfiles><rootfile full-path="{target}" media-type="application/oebps-package+xml"/></rootfiles></container>',
            "EPUB/package.opf": '<package xmlns="http://www.idpf.org/2007/opf" version="3.0"/>',
        }
        alias = "EPUB/PACKAGE.OPF"
    else:
        target = "Doc_0/Document.xml" if exact_reference else "Doc_0/DOCUMENT.XML"
        entries = {
            "OFD.xml": f'<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016"><ofd:DocBody><ofd:DocRoot>{target}</ofd:DocRoot></ofd:DocBody></ofd:OFD>',
            "Doc_0/Document.xml": '<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016"/>',
        }
        alias = "Doc_0/DOCUMENT.XML"
    if exact_reference:
        entries[alias] = "<unreferenced/>"
    _write_zip_entries(str(path), entries)
    detection = detect_content_format(str(path))
    assert detection.structure_status is (StructureStatus.VALID if exact_reference else StructureStatus.INVALID)
