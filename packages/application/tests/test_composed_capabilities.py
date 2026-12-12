"""Machine document optimizers bind actual manifests, parameters and complete chains."""

from __future__ import annotations

from collections.abc import Callable
from copy import deepcopy
from dataclasses import replace
from pathlib import Path
from typing import Any

import pytest
from tests.support.machine_sources import write_source

from docwen_application.conversion_contracts import ConversionServiceError
from docwen_application.conversion_service import ConversionService
from docwen_core.detection import enforce_file_admission
from docwen_core.formats import get_media_type
from docwen_core.models import ArtifactManifest, ArtifactOwnership
from docwen_plugin_document.manifest import build_manifest as document_manifest
from docwen_plugin_optimizer_gongwen.manifest import build_manifest as gongwen_manifest
from docwen_runtime import capabilities

from ._conversion_service_support import _Committer, _Controller, _request

pytestmark = pytest.mark.integration


def _write_document(path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    if path.suffix in {".doc", ".wps"}:
        # Simulate only the legacy OLE directory, leaving sniffing and admission intact.
        from unittest.mock import Mock

        import olefile

        path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(504))
        ole = Mock()
        ole.listdir.return_value = [["WordDocument"]]
        monkeypatch.setattr(olefile, "OleFileIO", lambda _path: ole)
    else:
        write_source(path)


class _OptimizerController(_Controller):
    def __init__(self, projection: dict[str, Any]) -> None:
        super().__init__()
        self.projection = projection
        self.prepared: list[Any] = []

    def describe_runtime_capabilities(self) -> dict[str, Any]:
        return deepcopy(self.projection)

    def prepare_execution_cancellation(
        self, request: Any, *, batch: bool = False, on_reserved: Callable[[object], None] | None = None
    ) -> object:
        self.prepared.append(request)
        return super().prepare_execution_cancellation(request, batch=batch, on_reserved=on_reserved)


def _projection(
    monkeypatch: pytest.MonkeyPatch, *, office_available: bool = True, ocr_available: bool = True
) -> dict[str, Any]:
    gates = {"external_office.word": office_available, "python.rapidocr": ocr_available}
    monkeypatch.setattr(
        capabilities,
        "_gate_status",
        lambda gate: {"id": gate, "available": gates.get(gate, True)},
    )
    return capabilities.build_runtime_capability_projection(
        [document_manifest(), gongwen_manifest()], platform_id="windows"
    )


@pytest.mark.parametrize("ocr_available", [False, True])
def test_optional_ocr_availability_for_plain_and_optimized_document_export(
    monkeypatch: pytest.MonkeyPatch, ocr_available: bool
) -> None:
    service = ConversionService(
        _OptimizerController(_projection(monkeypatch, ocr_available=ocr_available)), _Committer()
    )
    catalog = {item.capability_id: item for item in service.list_capabilities()}
    for source in ("docx", "doc", "wps", "rtf", "odt"):
        for prefix in ("convert", "optimize.gongwen"):
            capability = catalog[f"{prefix}.{source}.to_markdown"]
            assert capability.availability == ("available" if ocr_available else "limited")
            assert {
                "dependency_id": "python.rapidocr",
                "required": False,
                "available": ocr_available,
            } in capability.dependencies


@pytest.mark.parametrize("source", ["doc", "wps", "rtf", "odt"])
def test_preconverted_documents_share_docx_ocr_constraints(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, source: str
) -> None:
    source_path = tmp_path / f"source.{source}"
    _write_document(source_path, monkeypatch)
    staging = tmp_path / "staging"
    staging.mkdir()
    controller = _OptimizerController(_projection(monkeypatch))
    service = ConversionService(controller, _Committer())
    request = _request(
        source_path,
        staging,
        capability_id=f"convert.{source}.to_markdown",
        media_type=get_media_type(source),
        options={"image_mode": "base64", "recognize_text": True, "ocr_placement": "image_md"},
    )
    request = replace(request, inputs=(replace(request.inputs[0], kind="document"),))
    with pytest.raises(ConversionServiceError) as error:
        service.plan(request)
    assert error.value.code == "option_value_invalid"
    assert not controller.prepared and not list(staging.iterdir())
    valid = replace(request, options={**request.options, "ocr_placement": "main_md"})
    assert service.plan(valid).effective_options["image_mode"] == "base64"


@pytest.mark.parametrize("source", ["docx", "doc", "wps", "rtf", "odt"])
@pytest.mark.parametrize("office_available", [False, True])
def test_optimizer_and_plain_conversion_share_complete_chain_availability(
    monkeypatch: pytest.MonkeyPatch, source: str, office_available: bool
) -> None:
    service = ConversionService(
        _OptimizerController(_projection(monkeypatch, office_available=office_available)), _Committer()
    )
    catalog = {item.capability_id: item for item in service.list_capabilities()}
    plain = catalog[f"convert.{source}.to_markdown"]
    optimized = catalog[f"optimize.gongwen.{source}.to_markdown"]
    assert (plain.availability != "unavailable") is (source == "docx" or office_available)
    assert (optimized.availability != "unavailable") is (source == "docx" or office_available)
    assert optimized.optimization_id == "gongwen" and optimized.operation == "transform"
    assert optimized.input_shape.slots[0].media_types == (get_media_type(source),)
    if source != "docx":
        assert {
            "dependency_id": "external_office.word",
            "required": True,
            "available": office_available,
        } in optimized.dependencies
    assert "attachment_of" in optimized.output_shape.relation_types


@pytest.mark.parametrize("source", ["docx", "doc", "wps", "rtf", "odt"])
def test_plan_preserves_admitted_source_and_uses_declared_optimizer_options(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, source: str
) -> None:
    source_path = tmp_path / f"source.{source}"
    _write_document(source_path, monkeypatch)
    staging = tmp_path / "staging"
    staging.mkdir()
    controller = _OptimizerController(_projection(monkeypatch))
    service = ConversionService(controller, _Committer())
    request = _request(
        source_path,
        staging,
        capability_id=f"optimize.gongwen.{source}.to_markdown",
        media_type=get_media_type(source),
        options={"recognize_text": False, "preserve_resources": True, "image_link_style": "markdown_embed"},
    )
    request = replace(request, inputs=(replace(request.inputs[0], kind="document"),))
    plan = service.plan(request)
    service.accept(plan.plan_id)
    prepared = controller.prepared[-1]
    assert prepared.action_name == "gongwen"
    assert prepared.input_refs[0].format == source
    assert enforce_file_admission(prepared).input_refs[0].format == source
    assert prepared.input_refs[0].path == str(source_path)
    assert prepared.options["to_md_enable_ocr"] is False
    assert prepared.options["to_md_keep_images"] is True
    assert "recognize_text" not in prepared.options
    assert "markdown_extensions" not in prepared.options
    assert plan.effective_options["numbering_scheme"] == "gongwen_standard"


@pytest.mark.parametrize("source", ["docx", "doc", "wps", "rtf", "odt"])
@pytest.mark.parametrize("route", ["convert", "optimize.gongwen"])
def test_document_chain_table_recognition_requires_effective_ocr(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, source: str, route: str
) -> None:
    path = tmp_path / f"source.{source}"
    _write_document(path, monkeypatch)
    staging = tmp_path / "staging"
    staging.mkdir()
    controller = _OptimizerController(_projection(monkeypatch))
    service = ConversionService(controller, _Committer())
    request = _request(path, staging, capability_id=f"{route}.{source}.to_markdown", media_type=get_media_type(source))
    request = replace(request, inputs=(replace(request.inputs[0], kind="document"),))
    for disabled in ({}, {"recognize_text": False}):
        with pytest.raises(ConversionServiceError) as error:
            service.plan(replace(request, options={**disabled, "recognize_tables": True}))
        assert error.value.code == "option_value_invalid"
        assert error.value.details == {"option_key": "recognize_tables"}
        plan = service.plan(replace(request, options={**disabled, "recognize_tables": False}))
        assert plan.effective_options["recognize_text"] is False
        assert plan.effective_options["recognize_tables"] is False
    assert not controller.prepared and not list(staging.iterdir())
    inherited = service.plan(replace(request, options={"recognize_text": True}))
    assert "recognize_tables" not in inherited.effective_options
    options = {"recognize_text": True, "recognize_tables": True, "image_mode": "base64"}
    plan = service.plan(replace(request, options=options))
    assert options.items() <= plan.effective_options.items()
    if route == "optimize.gongwen":
        assert "ocr_placement" not in plan.effective_options
    else:
        assert plan.effective_options["ocr_placement"] == "main_md"
    replay = service.plan(replace(request, options=plan.effective_options))
    assert replay.effective_options == plan.effective_options
    service.accept(replay.plan_id)
    [prepared] = controller.prepared
    assert prepared.options["to_md_enable_ocr"] is True
    assert prepared.options["recognize_tables"] is True
    assert "recognize_text" not in prepared.options


def test_optimizer_rejects_options_from_the_plain_route_and_invalid_enums(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    source = tmp_path / "source.docx"
    write_source(source)
    staging = tmp_path / "staging"
    staging.mkdir()
    service = ConversionService(_OptimizerController(_projection(monkeypatch)), _Committer())
    for options, code in (
        ({"ocr_placement": "image_md"}, "unsupported_options"),
        ({"ocr_language": "chi_sim"}, "option_value_invalid"),
    ):
        with pytest.raises(ConversionServiceError) as error:
            service.plan(
                _request(
                    source,
                    staging,
                    capability_id="optimize.gongwen.docx.to_markdown",
                    media_type=get_media_type("docx"),
                    options=options,
                )
            )
        assert error.value.code == code


def test_office_disappearing_before_acceptance_prevents_execution(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    source = tmp_path / "source.odt"
    write_source(source)
    staging = tmp_path / "staging"
    staging.mkdir()
    controller = _OptimizerController(_projection(monkeypatch))
    service = ConversionService(controller, _Committer())
    request = _request(
        source, staging, capability_id="optimize.gongwen.odt.to_markdown", media_type=get_media_type("odt")
    )
    plan = service.plan(replace(request, inputs=(replace(request.inputs[0], kind="document"),)))
    controller.projection = _projection(monkeypatch, office_available=False)
    with pytest.raises(ConversionServiceError) as error:
        service.accept(plan.plan_id)
    assert error.value.code == "capability_unavailable"
    assert error.value.details == {"missing_required_dependencies": ["external_office.word"]}
    assert not controller.prepared


def test_optimizer_attachment_is_a_document_relation(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    class Attachments(_OptimizerController):
        def execute_single(self, request: Any) -> Any:
            result = super().execute_single(request)
            attachment = Path(request.output_policy.output_dir) / "attachment.md"
            attachment.write_text("# Attachment\n", encoding="utf-8")
            return replace(
                result,
                artifacts=[
                    *result.artifacts,
                    ArtifactManifest(
                        artifact_id="artifact.attachment",
                        kind="auxiliary",
                        staging_path=str(attachment),
                        suggested_name="attachment.md",
                        media_type="text/markdown",
                        metadata={"source_kind": "gongwen_attachment", "attachment_ordinal": 1},
                        ownership=ArtifactOwnership("attachment_of", result.artifacts[0].artifact_id, "attachment", 0),
                    ),
                ],
            )

    source = tmp_path / "source.docx"
    write_source(source)
    staging = tmp_path / "staging"
    staging.mkdir()
    service = ConversionService(Attachments(_projection(monkeypatch)), _Committer())
    plan = service.plan(
        _request(source, staging, capability_id="optimize.gongwen.docx.to_markdown", media_type=get_media_type("docx"))
    )
    outcome = service.execute_accepted(service.accept(plan.plan_id))
    assert outcome.state == "completed" and outcome.bundle is not None
    assert outcome.bundle.relations[0].type == "attachment_of"
    assert {artifact.kind for artifact in outcome.bundle.artifacts} == {"document"}


@pytest.mark.parametrize("route", ["convert", "optimize.gongwen"])
def test_docx_hub_cannot_substitute_for_the_declared_source(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, route: str
) -> None:
    source = tmp_path / "source.docx"
    write_source(source)
    staging = tmp_path / "staging"
    staging.mkdir()
    controller = _OptimizerController(_projection(monkeypatch))
    service = ConversionService(controller, _Committer())
    request = _request(source, staging, capability_id=f"{route}.odt.to_markdown", media_type=get_media_type("odt"))
    with pytest.raises(ConversionServiceError) as error:
        service.plan(replace(request, inputs=(replace(request.inputs[0], kind="document"),)))
    assert error.value.code == "input_format_mismatch"
    assert not controller.prepared and not list(staging.iterdir())
