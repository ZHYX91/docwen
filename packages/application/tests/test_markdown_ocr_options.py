"""Machine OCR plans must remain valid when their effective options are resubmitted."""

from dataclasses import replace
from pathlib import Path

import pytest
from tests.support.machine_sources import write_source

from docwen_application.conversion_capabilities import CAPABILITY_BY_ID
from docwen_application.conversion_contracts import ConversionServiceError
from docwen_application.conversion_options import resolve_conversion_options
from docwen_application.conversion_requests import build_conversion_request
from docwen_application.conversion_service import ConversionService

from ._conversion_service_support import _Committer, _Controller, _request

pytestmark = pytest.mark.contract


class _ExportController(_Controller):
    _ROUTE_IDS = (
        *_Controller._ROUTE_IDS,
        "docwen_plugin_markup:html:md:convert",
        "docwen_plugin_markup:enex:md:convert",
    )


@pytest.mark.parametrize("source", ["docx", "html", "enex", "xlsx"])
@pytest.mark.parametrize("enabled", [None, False, True])
def test_base64_plan_round_trips_with_actual_placement(tmp_path: Path, source: str, enabled: bool | None) -> None:
    binding = CAPABILITY_BY_ID[f"convert.{source}.to_markdown"]
    ocr = "to_md_enable_ocr" if source == "xlsx" else "recognize_text"
    options: dict[str, object] = {"image_mode": "base64"}
    if enabled is not None:
        options[ocr] = enabled
    source_path = tmp_path / f"source.{source}"
    write_source(source_path)
    staging = tmp_path / "staging"
    staging.mkdir()
    service = ConversionService(_ExportController(), _Committer())
    request = _request(
        source_path, staging, capability_id=binding.capability_id, media_type=binding.input_media_type, options=options
    )
    plan = service.plan(request)
    assert plan.effective_options["ocr_placement"] == "main_md"
    assert request.options == options
    assert service.plan(replace(request, options=plan.effective_options)).effective_options == plan.effective_options
    runtime = build_conversion_request("task.ocr", request, binding, plan.effective_options)
    assert runtime.options["ocr_placement"] == "main_md"
    assert runtime.options["to_md_enable_ocr"] is bool(enabled)
    assert "recognize_tables" not in runtime.options
    with pytest.raises(ConversionServiceError) as error:
        service.plan(replace(request, options={**options, "ocr_placement": "image_md"}))
    assert error.value.code == "option_value_invalid"
    assert error.value.details == {"option_key": "ocr_placement"}
    assert not list(staging.iterdir())
    default = resolve_conversion_options({}, binding)
    assert default["ocr_placement"] == ("main_md" if source == "docx" else "image_md")
    explicit = {ocr: True, "image_mode": "file", "ocr_placement": "image_md"}
    assert resolve_conversion_options(explicit, binding)["ocr_placement"] == "image_md"


@pytest.mark.parametrize("source", ["docx", "html", "enex", "xlsx", "pdf", "ofd", "xps", "tiff"])
def test_table_recognition_requires_effective_ocr_and_preserves_omission(source: str) -> None:
    binding = CAPABILITY_BY_ID[f"convert.{source}.to_markdown"]
    ocr = "to_md_enable_ocr" if source == "xlsx" else "recognize_text"
    for options in ({}, {ocr: False}):
        with pytest.raises(ConversionServiceError) as error:
            resolve_conversion_options({**options, "recognize_tables": True}, binding)
        assert error.value.code == "option_value_invalid"
        assert error.value.details == {"option_key": "recognize_tables"}
        assert resolve_conversion_options({**options, "recognize_tables": False}, binding)["recognize_tables"] is False
    assert "recognize_tables" not in resolve_conversion_options({ocr: True}, binding)
    effective = resolve_conversion_options({ocr: True, "recognize_tables": True}, binding)
    assert effective["recognize_tables"] is True
    assert resolve_conversion_options(effective, binding) == effective
    if source in {"pdf", "ofd", "xps", "tiff"}:
        assert "ocr_placement" not in effective
