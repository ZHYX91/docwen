"""Structured clipboard uses Markdown presentation without inheriting its routes."""

from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from docwen_application.runtime_capability_catalog import parse_runtime_capability_catalog
from docwen_core.models.file_ref import FileRef
from docwen_gui.view_models._runtime_route_filter import RuntimeRouteSource, discover_runtime_route_choices
from docwen_gui.view_models.action_area_vm import ActionAreaViewModel
from docwen_plugin_markdown.plugin import MarkdownPlugin
from docwen_runtime import capabilities
from docwen_runtime.engine.route_resolver import RouteResolutionError, RouteResolver
from docwen_runtime.plugin_registry.registry import PluginRegistry

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]


@pytest.mark.parametrize("office", [False, True])
def test_exact_clipboard_routes_and_common_options(monkeypatch, office):
    monkeypatch.setattr(
        capabilities,
        "_gate_status",
        lambda gate: {"id": gate, "available": office or not gate.startswith("external_office.")},
    )
    plugin = MarkdownPlugin()
    projection = capabilities.build_runtime_capability_projection(
        [plugin.manifest], egress_guard_status={}, include_internal=True
    )
    runtime = SimpleNamespace(describe_runtime_capabilities=lambda: projection, has_runtime=True)
    vm = ActionAreaViewModel(Mock(controller=runtime))
    clip = RuntimeRouteSource("clipboard_document", "markdown")
    md = RuntimeRouteSource("md", "markdown")
    common = {"csv", "docx", "xlsx"}
    extra = {"doc", "ods", "odt", "pdf", "rtf", "wps", "xls"}
    for sources, targets in (
        ((clip,), common | {"md"}),
        ((md, clip), common),
        ((clip, md), common),
        ((clip, clip), common | {"md"}),
        ((md,), common | extra if office else common),
    ):
        choices = discover_runtime_route_choices(runtime, sources=sources, operation="conversion")
        assert set(choices.targets) == targets
        choice = choices.get("docx")
        assert choice is not None
        vm.setup_for_md_to_document("/input", source_inputs=sources)
        assert vm.target_format == "docx"
        if clip in sources:
            assert choice.options == ("template_name",)
            assert not vm.show_proofread and not vm.show_numbering
            vm.md_add_numbering = True
            vm.md_numbering_scheme = "not-installed"
            assert vm.numbering_ready
            assert vm.collect_options() == {}
        else:
            assert vm.show_proofread and vm.show_numbering
            assert "add_numbering" in vm.collect_options()

    catalog = parse_runtime_capability_catalog(projection)
    registry = PluginRegistry()
    registry.register(plugin)
    resolver = RouteResolver(registry)
    ref = FileRef(path="/input.dwclip", format=clip.detected_format, category=clip.source_category)
    for target in common | {"md"}:
        assert resolver.resolve(ref, target)[1].source_format == "clipboard_document"
    for target in extra:
        assert (
            catalog.resolve_route(
                detected_format=ref.format, workflow_category=ref.category, action_name="", target=target
            )
            is None
        )
        with pytest.raises(RouteResolutionError):
            resolver.resolve(ref, target)
    assert (
        catalog.resolve_action_route(
            detected_format=ref.format, workflow_category=ref.category, action_name="process_md_numbering"
        )
        is None
    )
    with pytest.raises(RouteResolutionError):
        resolver.resolve(ref, "md", "process_md_numbering")
