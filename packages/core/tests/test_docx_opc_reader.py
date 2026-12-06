"""Actual python-docx objects share OPC identity without rewriting input bytes."""

from __future__ import annotations

import hashlib
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile, ZipFile

import docx
import pytest
from docx import Document
from docx.document import Document as DocumentObject
from docx.opc.exceptions import PackageNotFoundError
from tests.support.opc import (
    ALIAS_ID,
    CYCLE_ID,
    EXTERNAL_ID,
    EXTERNAL_TARGET,
    add_unprojected_alias,
    create_office_package,
    vary_relationship_case,
    witness_png,
)

from docwen_core.docx_package_parts import DocxPackageParts
from docwen_core.docx_reader import load_docx_document
from docwen_core.opc_identity import opc_part_key

pytestmark = pytest.mark.unit


@pytest.mark.parametrize("as_stream", [False, True])
@pytest.mark.parametrize("physical_case", [False, True])
def test_docx_loader_keeps_graph_images_comments_and_input(
    tmp_path: Path, as_stream: bool, physical_case: bool
) -> None:
    source = tmp_path / "case.docx"
    create_office_package(source, "docx")
    vary_relationship_case(source, graph_witnesses=True, physical_case=physical_case)
    before = source.read_bytes()
    factory = docx.Document
    stream = BytesIO(before)
    document = load_docx_document(stream if as_stream else source)
    assert isinstance(document, DocumentObject)
    assert docx.Document is factory
    assert not stream.closed
    stream.close()
    assert [p.text for p in document.paragraphs][:2] == ["OPC TITLE WITNESS", "OPC BODY WITNESS １"]
    assert document.sections[0].header.paragraphs[0].text == "HEADER WITNESS"
    assert document.sections[0].footer.paragraphs[0].text == "FOOTER WITNESS"
    assert [comment.text for comment in document.comments] == ["EXISTING COMMENT WITNESS"]
    package = document.part.package
    assert package is not None
    assert package.rels[ALIAS_ID].target_part is document.part
    assert document.part.rels[CYCLE_ID].target_part is document.part
    assert package.rels[EXTERNAL_ID].target_ref == EXTERNAL_TARGET
    parts = list(package.iter_parts())
    assert len(parts) == len({opc_part_key(str(part.partname)) for part in parts})
    assert [part.blob for part in parts if part.content_type == "image/png"] == [witness_png()]
    output = tmp_path / "roundtrip.docx"
    document.save(str(output))
    reopened = Document(str(output))
    assert reopened.paragraphs[1].text == "OPC BODY WITNESS １"
    assert [comment.text for comment in reopened.comments] == ["EXISTING COMMENT WITNESS"]
    assert hashlib.sha256(source.read_bytes()).digest() == hashlib.sha256(before).digest()
    with ZipFile(source) as archive:
        roles = DocxPackageParts.from_package(archive)
        assert roles.document().name == ("WORD/DOCUMENT.XML" if physical_case else "word/document.xml")
        assert [opc_part_key(item.name) for item in roles.stories()] == [
            "word/document.xml",
            "word/header1.xml",
            "word/footer1.xml",
        ]


def test_docx_factory_retains_blank_stream_and_path_errors(tmp_path: Path) -> None:
    assert isinstance(load_docx_document(), DocumentObject)
    with pytest.raises(PackageNotFoundError):
        load_docx_document(str(tmp_path / "missing.docx"))
    with pytest.raises(BadZipFile):
        load_docx_document(BytesIO(b"not a ZIP"))


@pytest.mark.parametrize("directory", [False, True])
def test_docx_factory_matches_real_nonzip_path_behavior(tmp_path: Path, directory: bool) -> None:
    source = tmp_path / "source.docx"
    create_office_package(source, "docx")
    target = tmp_path / "expanded"
    if directory:
        with ZipFile(source) as package:
            package.extractall(target)
        expected = Document(str(target))
        actual = load_docx_document(target)
        assert actual.paragraphs[1].text == expected.paragraphs[1].text
    else:
        target.write_text("not a ZIP", encoding="utf-8")
        with pytest.raises(PackageNotFoundError):
            Document(str(target))
        with pytest.raises(PackageNotFoundError):
            load_docx_document(target)


@pytest.mark.parametrize("unknown_mode", [False, True])
@pytest.mark.parametrize("varied_case", [False, True])
def test_unprojected_docx_alias_does_not_gain_acceptance_or_duplicate_parts(
    tmp_path: Path, unknown_mode: bool, varied_case: bool
) -> None:
    source = tmp_path / "noncanonical.docx"
    create_office_package(source, "docx")
    add_unprojected_alias(source, unknown_mode=unknown_mode, varied_case=varied_case)
    before = source.read_bytes()
    if varied_case:
        with pytest.raises(KeyError):
            Document(str(source))
        with pytest.raises(KeyError):
            load_docx_document(source)
    else:
        expected = Document(str(source))
        actual = load_docx_document(source)
        expected_package, actual_package = expected.part.package, actual.part.package
        assert expected_package is not None and actual_package is not None
        assert actual_package.rels[ALIAS_ID].target_part is actual.part
        assert len(list(actual_package.iter_parts())) == len(list(expected_package.iter_parts()))
    assert source.read_bytes() == before
