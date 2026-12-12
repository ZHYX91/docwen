"""Merge buttons reflect the entire selection, even when its size stays the same."""

from pathlib import Path

import pytest

from docwen_gui.i18n import t

from ._main_window_projection_binding_support import window as window

pytestmark = pytest.mark.gui


@pytest.mark.parametrize(
    ("category", "first", "second", "action", "control"),
    [
        ("spreadsheet", "xlsx", "xls", "merge_tables", "_merge_tables_button"),
        ("image", "png", "heic", "merge_images_to_tiff", "_merge_tiff_button"),
    ],
)
def test_secondary_format_controls_the_merge_button(
    window, tmp_path, monkeypatch, category, first, second, action, control
):
    controller = window._view_model.controller
    projection = controller.describe_gui_runtime_capabilities()
    gate = {"id": "test.decoder", "available": False}
    projection["gates"].append(gate)
    merge = next(route for group in projection["sources"] for route in group["routes"] if route["action"] == action)
    merge["input_requirements"] = {second: ["test.decoder"]}
    monkeypatch.setattr(controller, "describe_gui_runtime_capabilities", lambda: projection)
    files = [str(tmp_path / f"input.{fmt}") for fmt in (first, second)]
    window._batch_list_vm.add_files(
        files, file_resolver=lambda path: {"workflow_category": category, "detected_format": Path(path).suffix[1:]}
    )
    vm = window._conversion_panel_vm
    vm.set_file_info(category, first, file_path=files[0], ui_mode="batch")
    button = getattr(window._conversion_panel, control)
    assert vm.aggregate_count(action) == 2
    assert not button.isEnabled() and button.toolTip() == t("main_window.route_unavailable")
    gate["available"] = True
    window._sync_aggregate_availability()
    assert button.isEnabled() and not button.toolTip()
