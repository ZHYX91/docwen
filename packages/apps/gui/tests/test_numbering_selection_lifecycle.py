"""Real saved numbering catalogs must agree with GUI choices and requests."""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QComboBox

from docwen_application.controller import ApplicationController
from docwen_bundle.config_port import ConfigPortAdapter
from docwen_bundle.runtime_factory import create_runtime_port
from docwen_gui.i18n import get_locale, set_locale, t
from docwen_gui.numbering_schemes import get_numbering_scheme_items
from docwen_gui.view_models.action_area_vm import ActionAreaViewModel
from docwen_gui.view_models.main_window_vm import MainWindowViewModel
from docwen_gui.view_models.settings_vm import SettingsViewModel
from docwen_gui.widgets.action_area import ActionArea
from docwen_gui.widgets.settings.document_tab import DocumentTab
from docwen_gui.widgets.settings.numbering_add_editor import NumberingAddDialog
from docwen_runtime.config import ConfigLoader

pytestmark = pytest.mark.gui
_PROJECT = Path(__file__).resolve().parents[4]
_CUSTOM = "selected_custom"


@pytest.fixture
def numbering_context(qapp, tmp_path: Path):
    loader = ConfigLoader(base_dir=_PROJECT / "configs", user_dir=tmp_path / "config")
    port = ConfigPortAdapter(loader)
    settings = SettingsViewModel(controller=ApplicationController(config_port=port))
    catalog = deepcopy(port.get("numbering.add", {}))
    catalog["settings"]["order"].append(_CUSTOM)
    catalog["schemes"][_CUSTOM] = {
        "name": "Selected custom scheme",
        "is_system": False,
        "locales": ["*"],
        "level_1": {"format": "{1.arabic_half}. "},
    }
    assert settings.persist_numbering_schemes_source(catalog)
    runtime = create_runtime_port(config_loader=loader)
    controller = ApplicationController(runtime_port=runtime, config_port=port)
    main = MainWindowViewModel(controller=controller)
    actions = ActionAreaViewModel(main)
    yield settings, actions, catalog
    controller.stop()


def _delete_selected_scheme(settings: SettingsViewModel, catalog: dict, monkeypatch: pytest.MonkeyPatch) -> None:
    editor = NumberingAddDialog(config_data=deepcopy(catalog), on_save=settings.persist_numbering_schemes_source)
    # Accept only the native confirmation boundary; the editor deletion and
    # production configuration persistence remain real.
    monkeypatch.setattr(editor, "_confirm", lambda *_args: True)
    editor._select_scheme(_CUSTOM)
    editor._delete_selected_scheme()
    assert _CUSTOM not in editor.schemes
    assert editor._save_to_disk()
    editor.close()


@pytest.mark.integration
@pytest.mark.pr_gate
@pytest.mark.release_gate
@pytest.mark.parametrize("route", ["document", "markdown"])
def test_removed_numbering_blocks_requests_and_preserves_recovery(
    numbering_context, qtbot, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, route: str
) -> None:
    settings, actions, catalog = numbering_context
    widget = ActionArea(view_model=actions)
    qtbot.addWidget(widget)
    if route == "document":
        actions.setup_for_document_file(str(tmp_path / "source.docx"))
    else:
        actions.setup_for_md_to_document(str(tmp_path / "source.md"))
    widget.show()

    def controls():
        if route == "document":
            return widget.doc_numbering_scheme_combo, widget.doc_add_numbering_cb, widget.document_to_md_button
        return widget.md_numbering_scheme_combo, widget.md_add_numbering_cb, widget.convert_docx_button

    combo, checkbox, button = controls()
    checkbox.setChecked(True)
    combo.setCurrentIndex(combo.findData(_CUSTOM))
    assert actions.collect_options()["numbering_scheme"] == _CUSTOM
    assert button.isEnabled()
    _delete_selected_scheme(settings, catalog, monkeypatch)
    # This is the state refresh used by MainWindow after a settings-source save.
    actions.refresh_optimization_choices()
    combo, checkbox, button = controls()
    assert combo.currentIndex() == -1
    assert combo.placeholderText() == t("action_area.numbering_scheme_unavailable")
    assert _CUSTOM in combo.accessibleDescription()
    assert actions.collect_options()["numbering_scheme"] == _CUSTOM
    assert not button.isEnabled()
    requested = []
    actions.conversion_requested.connect(lambda *args: requested.append(args))
    button.click()
    actions.request_conversion()
    assert requested == []

    checkbox.setChecked(False)
    assert button.isEnabled()
    button.click()
    assert len(requested) == 1 and requested[0][2]["add_numbering"] is False
    checkbox.setChecked(True)
    assert not button.isEnabled()

    assert settings.persist_numbering_schemes_source(catalog)
    actions.refresh_optimization_choices()
    combo, _checkbox, button = controls()
    assert combo.currentData() == _CUSTOM and button.isEnabled()
    assert combo.placeholderText() == ""
    button.click()
    assert len(requested) == 2 and requested[-1][2]["numbering_scheme"] == _CUSTOM

    _delete_selected_scheme(settings, catalog, monkeypatch)
    actions.refresh_optimization_choices()
    combo, _checkbox, button = controls()
    assert combo.currentIndex() == -1
    # The first real option can now be deliberately selected; it is no longer
    # visually selected while the model secretly keeps the removed ID.
    qtbot.keyClick(combo, Qt.Key.Key_Down)
    assert combo.currentIndex() == 0
    assert actions.collect_options()["numbering_scheme"] == combo.currentData()
    assert button.isEnabled()
    button.click()
    assert len(requested) == 3 and requested[-1][2]["numbering_scheme"] == combo.currentData()


@pytest.mark.integration
@pytest.mark.pr_gate
@pytest.mark.release_gate
def test_document_default_picker_exposes_a_removed_custom_scheme(numbering_context, qtbot, monkeypatch) -> None:
    settings, _actions, catalog = numbering_context
    settings.set_conversion_default("document", "to_md_default_scheme", _CUSTOM)
    settings.set_conversion_default("document", "to_md_add_numbering", True)
    page = DocumentTab(settings)
    qtbot.addWidget(page)
    combo = page._widgets["to_md_default_scheme"]
    assert isinstance(combo, QComboBox) and combo.currentData() == _CUSTOM
    _delete_selected_scheme(settings, catalog, monkeypatch)
    assert settings.config.conversion_defaults.document["to_md_default_scheme"] == _CUSTOM
    assert combo.currentIndex() == -1
    assert combo.placeholderText() == t("action_area.numbering_scheme_unavailable")
    qtbot.keyClick(combo, Qt.Key.Key_Down)
    assert combo.currentIndex() == 0
    assert settings.config.conversion_defaults.document["to_md_default_scheme"] == combo.currentData()


@pytest.mark.integration
@pytest.mark.pr_gate
@pytest.mark.release_gate
@pytest.mark.parametrize("padded", [False, True])
def test_existing_explicit_scheme_outside_picker_locale_remains_valid(numbering_context, qtbot, padded: bool) -> None:
    settings, actions, catalog = numbering_context
    catalog["schemes"][_CUSTOM]["locales"] = ["ja_JP"]
    previous = get_locale()
    try:
        set_locale("en_US")
        assert settings.persist_numbering_schemes_source(catalog)
        widget = ActionArea(view_model=actions)
        qtbot.addWidget(widget)
        actions.setup_for_document_file("source.docx")
        actions.doc_add_numbering = True
        selected = f" {_CUSTOM} " if padded else _CUSTOM
        actions.doc_numbering_scheme = selected
        assert _CUSTOM not in {value for _label, value in get_numbering_scheme_items(config_data=catalog)}
        assert widget.doc_numbering_scheme_combo.currentData() == _CUSTOM
        assert widget.doc_numbering_scheme_combo.currentText() == "Selected custom scheme"
        assert actions.numbering_ready and widget.document_to_md_button.isEnabled()
        assert actions.collect_options()["numbering_scheme"] == selected
    finally:
        set_locale(previous)


@pytest.mark.parametrize("locale", sorted(path.stem for path in (_PROJECT / "i18n/locales").glob("*.toml")))
def test_unavailable_selection_has_localized_feedback(qapp, locale: str) -> None:
    from docwen_gui.numbering_schemes import select_numbering_scheme

    previous = get_locale()
    try:
        set_locale(locale)
        combo = QComboBox()
        combo.addItem("Available", "available")
        select_numbering_scheme(combo, "removed", config_data={"schemes": {"available": {"name": "Available"}}})
        assert combo.currentIndex() == -1
        assert combo.placeholderText() == t("action_area.numbering_scheme_unavailable") != ""
        assert "removed" in combo.accessibleDescription() and combo.accessibleDescription() == combo.toolTip()
        combo.close()
    finally:
        set_locale(previous)
