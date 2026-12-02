"""Shared numbering editors opened from either input settings page."""

from __future__ import annotations

from collections.abc import Callable, Mapping

from PySide6.QtCore import QSignalBlocker
from PySide6.QtWidgets import QCheckBox, QPushButton

from ...i18n import t
from ...view_models.settings_vm import SECTION_TEXT, SettingsViewModel
from .base_tab import BaseSettingsTab


def _draft_mapping(value: object) -> dict[str, object]:
    if not isinstance(value, Mapping):
        return {}
    return {str(key): item for key, item in value.items()}


class NumberingEditors:
    def __init__(
        self,
        tab: BaseSettingsTab,
        view_model: SettingsViewModel,
        on_changed: Callable[[], None],
    ) -> None:
        self._tab = tab
        self._vm = view_model
        self._on_changed = on_changed
        self._vm.config_reloaded.connect(on_changed)
        self._vm.config_reloaded.connect(self._reload_handwritten_checkbox)
        self._vm.config_changed.connect(self._on_config_changed)
        _card, form = tab.add_settings_card(
            t("settings.text.numbering_settings_section", "Numbering Settings"),
            t(
                "settings.text.numbering_settings_desc",
                "Incoming text and Incoming documents open the same global numbering configuration. Saving in either "
                "editor takes effect immediately and is not undone by Cancel in this Settings window.",
            ),
            object_name="numberingEditorsCard",
        )
        self.include_handwritten_checkbox = QCheckBox(
            t("settings.text.include_handwritten_numbering", "Also remove common handwritten numbering"),
            tab,
        )
        self.include_handwritten_checkbox.setObjectName("includeHandwrittenNumbering")
        self.include_handwritten_checkbox.setToolTip(
            t(
                "settings.text.include_handwritten_numbering_tooltip",
                "Also remove common manually typed numbering that does not match an enabled scheme.",
            )
        )
        self.include_handwritten_checkbox.setChecked(self._include_handwritten_enabled())
        self.include_handwritten_checkbox.toggled.connect(self._on_include_handwritten_toggled)
        form.addRow(self.include_handwritten_checkbox)

        self.add_button = QPushButton(
            t("settings.text.edit_numbering_add", "Edit Numbering Addition Schemes"), tab
        )
        self.add_button.clicked.connect(self._open_numbering_scheme_editor)
        form.addRow(self.add_button)

    def _include_handwritten_enabled(self) -> bool:
        cleanup = _draft_mapping(self._vm.config.text.numbering_clean_rules)
        settings = _draft_mapping(cleanup.get("settings"))
        return settings.get("include_handwritten") is True

    def _reload_handwritten_checkbox(self) -> None:
        with QSignalBlocker(self.include_handwritten_checkbox):
            self.include_handwritten_checkbox.setChecked(self._include_handwritten_enabled())

    def _on_config_changed(self, section: str, key: str, _value: object) -> None:
        if section == SECTION_TEXT and key == "numbering_clean_rules":
            self._reload_handwritten_checkbox()

    def _on_include_handwritten_toggled(self, enabled: bool) -> None:
        cleanup = _draft_mapping(self._vm.config.text.numbering_clean_rules)
        settings = _draft_mapping(cleanup.get("settings"))
        settings["include_handwritten"] = bool(enabled)
        cleanup["settings"] = settings
        self._vm.set_field(SECTION_TEXT, "numbering_clean_rules", cleanup)

    # ── Editor dialogs ──────────────────────────────────────────────────────

    def _open_numbering_scheme_editor(self) -> None:
        """Open the full numbering addition scheme editor (NumberingAddDialog)."""
        from .numbering_add_editor import NumberingAddDialog

        config = self._vm.config
        ns = _draft_mapping(config.text.numbering_schemes)
        settings = _draft_mapping(ns.get("settings"))
        order = settings.get("order", [])
        current_data = {
            "number_styles": _draft_mapping(ns.get("number_styles")),
            "schemes": _draft_mapping(ns.get("schemes")),
            "settings": {
                "default_scheme": config.text.default_scheme,
                "order": list(order) if isinstance(order, list) else [],
            },
        }

        dlg = NumberingAddDialog(
            self._tab,
            config_data=current_data,
            on_save=self._on_numbering_schemes_saved,
        )
        dlg.exec()

    def _on_numbering_schemes_saved(self, schemes_data: dict) -> bool:
        ok = self._vm.persist_numbering_schemes_source(schemes_data)
        if not ok:
            from PySide6.QtWidgets import QMessageBox

            QMessageBox.warning(
                self._tab,
                t("common.save_failed", "Save Failed"),
                t(
                    "settings.text.save_numbering_schemes_failed",
                    "Failed to save numbering schemes to disk. Changes were not persisted.",
                ),
            )
            return False
        default_scheme = schemes_data.get("settings", {}).get("default_scheme", "")
        updates: dict[str, object] = {"numbering_schemes": schemes_data}
        if isinstance(default_scheme, str) and default_scheme:
            updates["default_scheme"] = default_scheme
        self._vm.set_field_batch(SECTION_TEXT, updates)
        self._on_changed()
        return True

