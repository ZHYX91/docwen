"""Admit real XPS packages through their OPC start relationship, not a filename."""

from __future__ import annotations

from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile

import fitz
import pytest
from tests.support.xps import create_minimal_xps

from docwen_core.detection import detect_content_format
from docwen_core.models.file_inspection import StructureStatus

pytestmark = pytest.mark.contract

_CONTENT_TYPE = "application/vnd.ms-package.xps-fixeddocumentsequence+xml"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _rewrite(path: Path, changes: dict[str, str | None]) -> None:
    with ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    for name, body in changes.items():
        if body is None:
            parts.pop(name)
        else:
            parts[name] = body.encode("utf-8")
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, body in parts.items():
            archive.writestr(name, body)


@pytest.mark.parametrize("sequence_part", ["FixedDocSeq.fdseq", "Payload/Root.sequence"])
@pytest.mark.parametrize("absolute_target", [False, True])
def test_start_relationship_selects_a_real_xps_at_any_package_path(
    tmp_path: Path, sequence_part: str, absolute_target: bool
) -> None:
    path = tmp_path / "renamed.xps"
    create_minimal_xps(path, sequence_part=sequence_part)
    if not absolute_target:
        with ZipFile(path) as archive:
            relationships = archive.read("_rels/.rels").decode()
        _rewrite(
            path, {"_rels/.rels": relationships.replace(f'Target="/{sequence_part}"', f'Target="{sequence_part}"')}
        )
    # An independent reader verifies that the fixture is a real two-page XPS.
    with fitz.open(path) as document:
        assert len(document) == 2
        assert document[0].get_pixmap().samples != document[1].get_pixmap().samples
    detection = detect_content_format(str(path))
    assert detection.format == "xps"
    assert detection.structure_status is StructureStatus.VALID


@pytest.mark.parametrize("default_type", ["application/xml", _CONTENT_TYPE])
def test_xps_specific_content_type_overrides_extension_default(tmp_path: Path, default_type: str) -> None:
    path = tmp_path / "override.xps"
    create_minimal_xps(path)
    with ZipFile(path) as archive:
        content_types = archive.read("[Content_Types].xml").decode()
    _rewrite(
        path,
        {
            "[Content_Types].xml": content_types.replace(
                "</Types>", f'<Default Extension="fdseq" ContentType="{default_type}"/></Types>'
            )
        },
    )
    detection = detect_content_format(str(path))
    assert detection.format == "xps"
    assert detection.structure_status is StructureStatus.VALID


@pytest.mark.parametrize(
    "defect",
    [
        "missing",
        "duplicate",
        "external",
        "unknown-mode",
        "uri",
        "traversal",
        "absolute-traversal",
        "missing-target",
        "wrong-namespace",
    ],
)
def test_invalid_start_relationship_is_rejected(tmp_path: Path, defect: str) -> None:
    path = tmp_path / "invalid.xps"
    create_minimal_xps(path)
    with ZipFile(path) as archive:
        root = ElementTree.fromstring(archive.read("_rels/.rels"))
    relationship = root[0]
    if defect == "missing":
        root.remove(relationship)
    elif defect == "duplicate":
        duplicate = ElementTree.SubElement(root, relationship.tag, relationship.attrib)
        duplicate.set("Id", "R2")
    elif defect in {"external", "unknown-mode"}:
        relationship.set("TargetMode", "External" if defect == "external" else "Unexpected")
    elif defect == "wrong-namespace":
        root.tag = "{urn:unexpected}Relationships"
    else:
        relationship.set(
            "Target",
            {
                "uri": "https://example.invalid/root.fdseq",
                "traversal": "../FixedDocumentSequence.fdseq",
                "absolute-traversal": "/../FixedDocumentSequence.fdseq",
                "missing-target": "/Missing.fdseq",
            }[defect],
        )
    _rewrite(path, {"_rels/.rels": ElementTree.tostring(root, encoding="unicode")})
    detection = detect_content_format(str(path))
    assert detection.format == "xps"
    assert detection.structure_status is StructureStatus.INVALID
    assert detection.detail_code == "FILE_CONTAINER_INVALID"


@pytest.mark.parametrize("duplicate_part", ["_rels/.rels", "Payload/Root.sequence"])
def test_duplicate_start_package_parts_are_rejected(tmp_path: Path, duplicate_part: str) -> None:
    path = tmp_path / "duplicate.xps"
    create_minimal_xps(path, sequence_part="Payload/Root.sequence")
    with ZipFile(path, "a") as archive, pytest.warns(UserWarning, match="Duplicate name"):
        archive.writestr(duplicate_part, archive.read(duplicate_part))
    detection = detect_content_format(str(path))
    assert detection.structure_status is StructureStatus.INVALID
    assert "duplicate required part" in detection.detail_message


@pytest.mark.parametrize("duplicate", [False, True])
def test_start_part_content_type_must_be_unambiguous_and_match(tmp_path: Path, duplicate: bool) -> None:
    path = tmp_path / "wrong-type.xps"
    create_minimal_xps(path, sequence_part="Payload/Root.sequence")
    with ZipFile(path) as archive:
        content_types = archive.read("[Content_Types].xml").decode()
    if duplicate:
        content_types = content_types.replace(
            "</Types>", f'<Override PartName="/Payload/Root.sequence" ContentType="{_CONTENT_TYPE}"/></Types>'
        )
    else:
        content_types = content_types.replace(_CONTENT_TYPE, "application/xml")
    _rewrite(path, {"[Content_Types].xml": content_types})
    detection = detect_content_format(str(path))
    assert detection.structure_status is StructureStatus.INVALID
    assert detection.detail_code == "FILE_CONTAINER_INVALID"
