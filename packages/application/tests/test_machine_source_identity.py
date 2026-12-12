"""Machine source declarations cannot redirect an admitted conversion."""

from dataclasses import replace
from pathlib import Path

import pytest
from tests.support.machine_sources import write_source

from docwen_application import conversion_service
from docwen_application.conversion_capabilities import CAPABILITY_BY_ID
from docwen_application.conversion_contracts import (
    ENEX_TO_MARKDOWN_CAPABILITY_ID,
    IMAGES_MERGE_TO_TIFF_CAPABILITY_ID,
    ConversionServiceError,
)
from docwen_application.conversion_requests import build_conversion_request
from docwen_application.conversion_service import ConversionService
from docwen_core.detection import FileAdmissionError, enforce_file_admission, inspect_file
from docwen_core.formats import get_media_type

from ._conversion_service_support import _Committer, _Controller, _request, _request_many

pytestmark = pytest.mark.integration


class _MarkupController(_Controller):
    _ROUTE_IDS = (
        *_Controller._ROUTE_IDS,
        "docwen_plugin_markup:enex:md:convert",
        "docwen_plugin_markup:html:md:convert",
    )


@pytest.mark.parametrize("relative", ["tests/fixtures/files/clipboard-office/rich-derived.html", "assets/icon.png"])
def test_valid_digest_cannot_redirect_enex_to_a_different_source(tmp_path: Path, relative: str) -> None:
    source = Path(__file__).resolve().parents[3] / relative
    original = source.read_bytes()
    controller = _MarkupController()
    service = ConversionService(controller, _Committer())
    request = _request(
        source, tmp_path, capability_id=ENEX_TO_MARKDOWN_CAPABILITY_ID, media_type=get_media_type("enex")
    )
    with pytest.raises(ConversionServiceError) as error:
        service.plan(request)
    assert error.value.code == "input_format_mismatch"
    runtime = build_conversion_request("test", request, CAPABILITY_BY_ID[request.capability_id], {})
    with pytest.raises(FileAdmissionError) as denied:
        enforce_file_admission(runtime)
    assert denied.value.error_type == "input_format_mismatch"
    assert not controller.requests and source.read_bytes() == original and not list(tmp_path.iterdir())


@pytest.mark.parametrize("phase", ["accept", "execute"])
def test_recheck_content_identity_even_if_digest_is_unchanged(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, phase: str
) -> None:
    source = tmp_path / "source.enex"
    write_source(source)
    staging = tmp_path / "staging"
    staging.mkdir()
    controller = _MarkupController()
    service = ConversionService(controller, _Committer())
    request = _request(source, staging, capability_id=ENEX_TO_MARKDOWN_CAPABILITY_ID, media_type=get_media_type("enex"))
    plan = service.plan(request)
    if phase == "execute":
        service.accept(plan.plan_id, "task.identity")
    drifted = replace(inspect_file(str(source)), detected_format="html")
    monkeypatch.setattr(conversion_service, "inspect_file", lambda _path: drifted)
    with pytest.raises(ConversionServiceError) as error:
        if phase == "accept":
            service.accept(plan.plan_id)
        else:
            service.execute_accepted("task.identity")
    assert error.value.code == "input_format_mismatch"
    assert controller.released == (["task.identity"] if phase == "execute" else [])
    assert not controller.requests and not list(staging.iterdir())


def test_merge_validates_even_secondary_image_types_and_normalizes_aliases(tmp_path: Path) -> None:
    paths = [tmp_path / "photo.jpg", tmp_path / "page.tif"]
    for path in paths:
        write_source(path)
    staging = tmp_path / "staging"
    staging.mkdir()
    service = ConversionService(_Controller(), _Committer())
    request = _request_many(
        paths,
        staging,
        capability_id=IMAGES_MERGE_TO_TIFF_CAPABILITY_ID,
        media_types=["image/jpeg", "image/tiff"],
    )
    plan = service.plan(request)
    runtime = build_conversion_request("test", request, CAPABILITY_BY_ID[request.capability_id], plan.effective_options)
    assert [ref.format for ref in enforce_file_admission(runtime).input_refs] == ["jpeg", "tiff"]
    first, second = request.inputs
    with pytest.raises(ConversionServiceError) as error:
        service.plan(replace(request, inputs=(first, replace(second, media_type="image/png"))))
    assert error.value.code == "input_format_mismatch"
    assert not list(staging.iterdir())


def test_preconversion_rechecks_the_copy_before_opening_office(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from hashlib import sha256
    from unittest.mock import Mock

    from docwen_application.controller import ApplicationController
    from docwen_application.ports.runtime import RuntimePort
    from docwen_application.preconversion import pre_converter
    from docwen_core.models import ConversionRequest, FileRef, OutputPolicy

    source = tmp_path / "writer.rtf"
    write_source(source)
    staging = tmp_path / "output"
    staging.mkdir()
    request = ConversionRequest(
        request_id="machine.snapshot",
        input_refs=[
            FileRef(
                str(source),
                "rtf",
                "document",
                media_type=get_media_type("rtf"),
                metadata={
                    "machine_input_id": "source",
                    "machine_input_size_bytes": source.stat().st_size,
                    "machine_input_sha256": sha256(source.read_bytes()).hexdigest(),
                },
            )
        ],
        target_format="md",
        output_policy=OutputPolicy(output_dir=str(staging)),
    )
    snapshot = pre_converter._prepare_protective_snapshot

    def swap_before_copy(path, destination, cancel):
        path.write_bytes(path.read_bytes().replace(b"Source", b"Change"))
        return snapshot(path, destination, cancel)

    monkeypatch.setattr(pre_converter, "_prepare_protective_snapshot", swap_before_copy)
    bridge = Mock(side_effect=AssertionError("unexpected bridge"))
    monkeypatch.setattr(pre_converter, "convert_with_backend_priority", bridge)
    runtime = Mock(spec=RuntimePort)
    result = ApplicationController(runtime_port=runtime).execute_single(request)
    assert result.error and result.error.diagnostic_code == "PRECONVERSION_SOURCE_CHANGED"
    bridge.assert_not_called()
    runtime.execute.assert_not_called()
    assert not list(staging.iterdir())
