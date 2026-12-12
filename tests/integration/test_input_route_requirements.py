"""Input-specific dependencies across discovery, preparation and real Runtime dispatch."""

from __future__ import annotations

from hashlib import sha256
from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from docwen_application.controller import CapabilityUnavailableError
from docwen_application.conversion_contracts import (
    ConversionPlanRequest,
    ConversionServiceError,
    LocalInputHandle,
    StagingOutputTarget,
)
from docwen_application.conversion_service import ConversionService
from docwen_application.runtime_capability_catalog import parse_runtime_capability_catalog
from docwen_cli.commands.execution_routes import resolve_runtime_route
from docwen_cli.commands.inspect import _discover_supported_actions
from docwen_core.models import ConversionRequest, FileRef, OutputPolicy
from docwen_gui.view_models._runtime_route_filter import RuntimeRouteSource, discover_runtime_route_choices
from docwen_plugin_image.plugin import ImagePlugin
from docwen_plugin_markup.plugin import MarkupPlugin
from docwen_plugin_spreadsheet.plugin import SpreadsheetPlugin
from docwen_runtime import capabilities
from docwen_runtime.engine.route_resolver import RouteResolver
from docwen_runtime.engine.task_manager import TaskManager
from docwen_runtime.output.finalizer import OutputFinalizer
from docwen_runtime.plugin_registry.registry import PluginRegistry
from docwen_runtime.workspace.manager import WorkspaceManager
from tests.support.machine_sources import write_source

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]


@pytest.fixture
def runtime(monkeypatch):
    missing = set()
    monkeypatch.setattr(capabilities, "_gate_status", lambda gate: {"id": gate, "available": gate not in missing})
    plugins = [ImagePlugin(), SpreadsheetPlugin(), MarkupPlugin()]

    def describe():
        return capabilities.build_runtime_capability_projection(
            [plugin.manifest for plugin in plugins], egress_guard_status={}
        )

    return SimpleNamespace(plugins=plugins, missing=missing, describe_runtime_capabilities=describe, has_runtime=True)


@pytest.mark.parametrize(
    ("category", "native", "secondary", "gate", "action", "command", "target"),
    [
        *(
            ("spreadsheet", "xlsx", fmt, "external_office.spreadsheet", "merge_tables", "merge tables", "xlsx")
            for fmt in ("xls", "ods", "et")
        ),
        *(
            ("image", "png", fmt, "python.pillow_heif", "merge_images_to_tiff", "merge images", "png")
            for fmt in ("heic", "heif")
        ),
    ],
)
def test_unavailable_secondary_source_blocks_the_whole_action(
    runtime, tmp_path, category, native, secondary, gate, action, command, target
):
    secondary_info = SimpleNamespace(detected_format=secondary, workflow_category=category)
    sources = (RuntimeRouteSource(native, category), RuntimeRouteSource(secondary, category))

    def choices():
        return discover_runtime_route_choices(runtime, sources=sources, operation="action", action_name=action).choices

    [choice] = choices()
    first, second = choice.routes
    assert first.id == second.id
    assert gate in second.required_capabilities and gate not in first.required_capabilities
    assert command in _discover_supported_actions(runtime, secondary, category)[0]
    runtime.missing.add(gate)
    assert not choices()
    assert discover_runtime_route_choices(runtime, sources=(sources[1],), operation="conversion").get(target) is None
    assert command not in _discover_supported_actions(runtime, secondary, category)[0]
    assert command in _discover_supported_actions(runtime, native, category)[0]
    if category == "spreadsheet":
        assert command in _discover_supported_actions(runtime, "csv", category)[0]
    else:
        assert "convert" not in _discover_supported_actions(runtime, secondary, category)[0]
        assert "convert" in _discover_supported_actions(runtime, native, category)[0]
    catalog = parse_runtime_capability_catalog(runtime.describe_runtime_capabilities())
    with pytest.raises(CapabilityUnavailableError):
        resolve_runtime_route(catalog, secondary_info, action, "")
    with pytest.raises(CapabilityUnavailableError):
        resolve_runtime_route(catalog, secondary_info, "", target)
    registry = PluginRegistry()
    for plugin in runtime.plugins:
        registry.register(plugin)
    manager = TaskManager(
        registry, RouteResolver(registry), WorkspaceManager(root_dir=str(tmp_path / "runtime")), OutputFinalizer()
    )
    request = ConversionRequest(
        request_id="merge-inputs",
        input_refs=[
            FileRef(path=str(tmp_path / f"file.{fmt}"), format=fmt, category=category) for fmt in (native, secondary)
        ],
        target_format=choice.target,
        action_name=action,
        output_policy=OutputPolicy(output_dir=str(tmp_path / "output")),
    )
    result = manager.execute_single(request)
    assert result.error and result.error.error_type == "dependency_missing" and gate in result.error.message
    assert not (tmp_path / "output").exists()


@pytest.mark.parametrize("fmt", ["html", "enex", "xlsx", "tiff"])
@pytest.mark.parametrize("available", [False, True])
def test_machine_plan_reports_runtime_ocr_limitations_and_rejects_dependency_drift(runtime, tmp_path, fmt, available):
    if not available:
        runtime.missing.add("python.rapidocr")
    service = ConversionService(runtime, Mock())
    capability = next(
        item for item in service.list_capabilities() if item.capability_id == f"convert.{fmt}.to_markdown"
    )
    assert capability.availability == ("available" if available else "limited")
    source = tmp_path / f"input.{fmt}"
    write_source(source)
    staging = tmp_path / "stage"
    staging.mkdir()
    handle = LocalInputHandle(
        "doc",
        str(source),
        capability.input_shape.slots[0].media_types[0],
        source.stat().st_size,
        sha256(source.read_bytes()).hexdigest(),
        "resource",
        "source",
        source.name,
    )
    plan = service.plan(
        ConversionPlanRequest(
            capability.capability_id,
            (handle,),
            StagingOutputTarget(str(staging)),
            {"to_md_enable_ocr" if fmt == "xlsx" else "recognize_text": True},
        )
    )
    assert plan.limitations == capability.limitations
    if not available:
        assert any("optional_capability_unavailable:python.rapidocr" in item["message"] for item in plan.limitations)
    runtime.missing.symmetric_difference_update({"python.rapidocr"})
    with pytest.raises(ConversionServiceError) as exc:
        service.accept(plan.plan_id)
    assert exc.value.code == "capability_changed" and not list(staging.iterdir())
