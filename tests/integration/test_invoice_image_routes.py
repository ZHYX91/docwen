"""Invoice discovery and CLI admission must agree for the real image invoice route."""

from types import SimpleNamespace

import pytest

from docwen_application.controller import CapabilityUnavailableError
from docwen_application.optimization_catalog import parse_optimization_catalog
from docwen_application.optimization_selection import OptimizationSource, select_optimizations
from docwen_application.runtime_capability_catalog import parse_runtime_capability_catalog
from docwen_cli.commands.execution_routes import resolve_runtime_route
from docwen_plugin_optimizer_invoice_cn.plugin import InvoicePlugin
from docwen_runtime import capabilities

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]


@pytest.mark.parametrize("decoder", [False, True])
def test_invoice_images_require_heif_decoder_only_for_heif_sources(monkeypatch, decoder):
    def status(gate):
        return {"id": gate, "available": gate != "python.pillow_heif" or decoder}

    monkeypatch.setattr(capabilities, "_gate_status", status)
    projection = capabilities.build_runtime_capability_projection([InvoicePlugin().manifest], egress_guard_status={})
    catalog = parse_runtime_capability_catalog(projection)
    optimizations = parse_optimization_catalog(projection)
    for fmt in ("heic", "heif", "png", "jpg", "webp", "tiff", "gif", "bmp"):
        info = SimpleNamespace(detected_format=fmt, workflow_category="image")
        choices = select_optimizations(optimizations, sources=(OptimizationSource(fmt, "image"),))
        if not decoder and fmt in ("heic", "heif"):
            assert not choices
            with pytest.raises(CapabilityUnavailableError):
                resolve_runtime_route(catalog, info, "invoice_cn", "md")
        else:
            [selected] = choices
            assert selected.resource.id == "invoice_cn"
            route = resolve_runtime_route(catalog, info, "invoice_cn", "md")
            assert route.id == selected.bindings[0].route_id
