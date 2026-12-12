"""The real PPTX loader retains parts, resources and aliases after closing input."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile, ZipFile

import pptx
import pytest
from pptx import Presentation
from pptx.exc import PackageNotFoundError
from pptx.presentation import Presentation as PresentationObject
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

from docwen_core.opc_identity import opc_part_key
from docwen_core.opc_reader import OpcContentTypes
from docwen_plugin_presentation.pptx_md.reader import load_presentation

pytestmark = pytest.mark.unit


def _titles(presentation: PresentationObject) -> list[str]:
    titles = []
    for slide in presentation.slides:
        title = slide.shapes.title
        assert title is not None
        titles.append(title.text)
    return titles


@pytest.mark.parametrize("as_stream", [False, True])
@pytest.mark.parametrize("physical_case", [False, True])
def test_pptx_loader_keeps_graph_images_order_and_input(
    tmp_path: Path, as_stream: bool, physical_case: bool, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "case.pptx"
    create_office_package(source, "pptx")
    vary_relationship_case(source, graph_witnesses=True, physical_case=physical_case)
    before = source.read_bytes()
    parsed_types = []
    original = OpcContentTypes.__init__

    def record_types(self, payload):
        parsed_types.append(payload)
        original(self, payload)

    monkeypatch.setattr(OpcContentTypes, "__init__", record_types)
    factory = pptx.Presentation
    stream = BytesIO(before)
    presentation = load_presentation(stream if as_stream else source)
    assert isinstance(presentation, PresentationObject)
    assert pptx.Presentation is factory
    assert len(parsed_types) == 1
    assert not stream.closed
    stream.close()
    assert _titles(presentation) == [
        "OPC SLIDE 1 WITNESS",
        "OPC SLIDE 2 WITNESS",
    ]
    part = presentation.part
    assert str(part.partname) == ("/PPT/PRESENTATION.XML" if physical_case else "/ppt/presentation.xml")
    package = part.package
    assert package._rels[ALIAS_ID].target_part is part
    assert part.rels[CYCLE_ID].target_part is part
    assert package._rels[EXTERNAL_ID].target_ref == EXTERNAL_TARGET
    parts = list(package.iter_parts())
    assert len(parts) == len({opc_part_key(str(part.partname)) for part in parts})
    assert [item.blob for item in parts if item.content_type == "image/png"] == [witness_png()]
    output = tmp_path / "roundtrip.pptx"
    presentation.save(str(output))
    assert _titles(Presentation(str(output))) == [
        "OPC SLIDE 1 WITNESS",
        "OPC SLIDE 2 WITNESS",
    ]
    assert source.read_bytes() == before


def test_pptx_factory_retains_blank_stream_and_path_errors(tmp_path: Path) -> None:
    assert isinstance(load_presentation(), PresentationObject)
    with pytest.raises(PackageNotFoundError):
        load_presentation(str(tmp_path / "missing.pptx"))
    with pytest.raises(BadZipFile):
        load_presentation(BytesIO(b"not a ZIP"))


@pytest.mark.parametrize("directory", [False, True])
def test_pptx_factory_matches_real_nonzip_path_behavior(tmp_path: Path, directory: bool) -> None:
    source = tmp_path / "source.pptx"
    create_office_package(source, "pptx")
    target = tmp_path / "expanded"
    if directory:
        with ZipFile(source) as package:
            package.extractall(target)
        expected = Presentation(str(target))
        actual = load_presentation(target)
        assert _titles(actual) == _titles(expected)
    else:
        target.write_text("not a ZIP", encoding="utf-8")
        with pytest.raises(PackageNotFoundError):
            Presentation(str(target))
        with pytest.raises(PackageNotFoundError):
            load_presentation(target)


@pytest.mark.parametrize("unknown_mode", [False, True])
@pytest.mark.parametrize("varied_case", [False, True])
def test_unprojected_pptx_alias_does_not_gain_acceptance_or_duplicate_parts(
    tmp_path: Path, unknown_mode: bool, varied_case: bool
) -> None:
    source = tmp_path / "noncanonical.pptx"
    create_office_package(source, "pptx")
    add_unprojected_alias(source, unknown_mode=unknown_mode, varied_case=varied_case)
    before = source.read_bytes()
    if unknown_mode and varied_case:
        with pytest.raises(KeyError):
            Presentation(str(source))
        with pytest.raises(KeyError):
            load_presentation(source)
        assert source.read_bytes() == before
        return
    expected = Presentation(str(source))
    actual = load_presentation(source)
    expected_parts = list(expected.part.package.iter_parts())
    actual_parts = list(actual.part.package.iter_parts())
    assert len(actual_parts) == len(expected_parts)
    assert len(actual_parts) == len({opc_part_key(str(part.partname)) for part in actual_parts})
    if varied_case:
        assert ALIAS_ID not in expected.part.package._rels
        assert ALIAS_ID not in actual.part.package._rels
    else:
        assert expected.part.package._rels[ALIAS_ID].target_part is expected.part
        assert actual.part.package._rels[ALIAS_ID].target_part is actual.part
    assert source.read_bytes() == before
