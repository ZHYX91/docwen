"""Settings for incoming Markdown and heading numbering."""

from __future__ import annotations

from collections.abc import Mapping
from typing import cast as _cast

from PySide6.QtCore import QSignalBlocker
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
)

from docwen_gui import numbering_schemes

from ...i18n import t
from ...view_models.settings_vm import SECTION_GUI, SECTION_TEXT, SettingsViewModel
from .base_tab import BaseSettingsTab
from .content_controls import MarkdownContentControls
from .numbering_editors import NumberingEditors


def _draft_mapping(value: object) -> dict[str, object]:
    """Project a dynamically assigned Settings draft value as a plain mapping."""
    if not isinstance(value, Mapping):
        return {}
    return {str(key): item for key, item in value.items()}


# ── TextTab ─────────────────────────────────────────────────────────────────


class TextTab(BaseSettingsTab):
    """Text conversion settings tab."""

    def __init__(self, view_model: SettingsViewModel) -> None:
        self._vm = view_model
        self._remove_numbering: QCheckBox = _cast(QCheckBox, None)
        self._include_handwritten_numbering: QCheckBox = _cast(QCheckBox, None)
        self._add_numbering: QCheckBox = _cast(QCheckBox, None)
        self._scheme_combo: QComboBox = _cast(QComboBox, None)
        super().__init__()
        self._load_values()
        self._vm.config_changed.connect(self._on_numbering_review_changed)
        self._vm.config_reloaded.connect(self._load_values)

    def _create_interface(self) -> None:
        self.set_tab_description(
            t(
                "settings.text.input_description",
                "Settings for incoming Markdown: generating documents, filling templates and processing headings.",
            )
        )
        _output_card, output_form = self.add_settings_card(t("settings.text.output_format"))
        self._output_format_combo = self.create_combobox(
            [("DOCX", "docx"), ("XLSX", "xlsx")],
            t("settings.text.output_format_hint"),
        )
        self._output_format_combo.currentIndexChanged.connect(self._on_output_format_changed)
        self.add_form_row(output_form, t("settings.text.output_format"), self._output_format_combo)
        self._content_controls = MarkdownContentControls(self, self._vm)
        # ── MD to DOCX numbering card ───────────────────────────────────
        _card1, form1 = self.add_settings_card(
            t("settings.text.md_to_docx_section", "MD to DOCX — Numbering Options"),
            object_name="textNumberingCard",
        )
        self._remove_numbering = self.create_settings_toggle(
            t("settings.text.remove_numbering", "Remove existing numbering from headings"),
            t("settings.text.remove_numbering_tooltip", "Strip heading numbers when converting MD to DOCX"),
        )
        self.add_form_row(form1, "", self._remove_numbering)
        self._include_handwritten_numbering = self.create_settings_toggle(
            t("settings.text.include_handwritten_numbering", "Also remove common handwritten numbering"),
            t(
                "settings.text.include_handwritten_numbering_tooltip",
                "Also remove common manually typed numbering that does not match an enabled scheme.",
            ),
        )
        self._include_handwritten_numbering.setObjectName("includeHandwrittenNumbering")
        self.add_form_row(form1, "", self._include_handwritten_numbering)
        self._include_handwritten_numbering.toggled.connect(self._on_include_handwritten_numbering_changed)

        self._add_numbering = self.create_settings_toggle(
            t("settings.text.add_numbering", "Add numbering to headings"),
            t("settings.text.add_numbering_tooltip", "Add hierarchical numbering to headings in the output DOCX"),
        )
        self.add_form_row(form1, "", self._add_numbering)

        # Numbering scheme combo (enabled only when add_numbering is checked)
        self._scheme_combo = self.create_combobox(
            numbering_schemes.get_numbering_scheme_items(
                config_data=self._vm.config.text.numbering_schemes,
            ),
            t("settings.text.scheme_tooltip", "Choose numbering scheme for heading numbering"),
        )
        self._add_numbering.stateChanged.connect(lambda state: self._scheme_combo.setEnabled(bool(state)))
        self._remove_numbering.stateChanged.connect(self._on_remove_numbering_changed)
        self._add_numbering.stateChanged.connect(self._on_add_numbering_changed)
        self._scheme_combo.currentIndexChanged.connect(self._on_scheme_changed)
        self.add_form_row(form1, t("settings.text.scheme_label", "Numbering Scheme:"), self._scheme_combo)

        # Heading numbering output mode (render mode)
        self._render_mode_combo = self.create_combobox(
            [
                (t("settings.text.render_mode_text", "Text"), "text"),
                (t("settings.text.render_mode_word_native", "Word native"), "word_native"),
            ],
            t(
                "settings.text.render_mode_hint",
                "Text = write numbers into headings; Word native = use Word multilevel list numbering",
            ),
        )
        self._render_mode_combo.setEnabled(self._add_numbering.isChecked())
        self._add_numbering.stateChanged.connect(lambda state: self._render_mode_combo.setEnabled(bool(state)))
        self._render_mode_combo.currentIndexChanged.connect(self._on_render_mode_changed)
        self.add_form_row(
            form1,
            t("settings.text.render_mode_label", "Heading numbering output mode:"),
            self._render_mode_combo,
        )

        row, self._numbering_comments = self._create_toggle_with_info(
            t("settings.text.numbering_comments_label"),
            t("settings.text.numbering_comments_help"),
        )
        self._numbering_comments.setObjectName("textNumberingComments")
        form1.addRow(row)
        self._numbering_comments.toggled.connect(
            lambda enabled: self._vm.set_field(SECTION_TEXT, "gongwen_numbering_comments", enabled)
        )

        self._numbering_editors = NumberingEditors(self, self._vm, self._refresh_scheme_combo_items)

    # ── Value loading ───────────────────────────────────────────────────────

    def _load_values(self) -> None:
        self._content_controls.reload_from_config()
        config = self._vm.config
        with QSignalBlocker(self._output_format_combo):
            self.set_combo_data(self._output_format_combo, config.gui.md_default_template)
        text = config.text
        self._refresh_scheme_combo_items(text.default_scheme)

        with QSignalBlocker(self._remove_numbering):
            self._remove_numbering.setChecked(text.remove_numbering)
        cleanup_settings = _draft_mapping(_draft_mapping(text.numbering_clean_rules).get("settings"))
        with QSignalBlocker(self._include_handwritten_numbering):
            self._include_handwritten_numbering.setChecked(cleanup_settings.get("include_handwritten") is True)
        with QSignalBlocker(self._add_numbering):
            self._add_numbering.setChecked(text.add_numbering)
        if self._scheme_combo is not None:
            with QSignalBlocker(self._scheme_combo):
                self._scheme_combo.setEnabled(text.add_numbering)
                self.set_combo_data(self._scheme_combo, text.default_scheme)
        if hasattr(self, "_render_mode_combo") and self._render_mode_combo is not None:
            with QSignalBlocker(self._render_mode_combo):
                self._render_mode_combo.setEnabled(text.add_numbering)
                self.set_combo_data(self._render_mode_combo, text.heading_numbering_render_mode)
        self._load_numbering_review_values()

    def _load_numbering_review_values(self) -> None:
        text = self._vm.config.text
        with QSignalBlocker(self._numbering_comments):
            self._numbering_comments.setChecked(text.gongwen_numbering_comments)

    def _on_numbering_review_changed(self, section: str, key: str, _value: object) -> None:
        if section == SECTION_TEXT and key == "gongwen_numbering_comments":
            self._load_numbering_review_values()

    def reload_from_config(self) -> None:
        self._load_values()

    def _refresh_scheme_combo_items(self, selected_scheme: str = "") -> None:
        if self._scheme_combo is None:
            return
        items = numbering_schemes.get_numbering_scheme_items(
            config_data=self._vm.config.text.numbering_schemes,
        )
        selected_scheme = selected_scheme or self._vm.config.text.default_scheme
        with QSignalBlocker(self._scheme_combo):
            self._scheme_combo.clear()
            for label, scheme_id in items:
                self._scheme_combo.addItem(label, scheme_id)
            if selected_scheme:
                self.set_combo_data(self._scheme_combo, selected_scheme)

    # ── Signal handlers ─────────────────────────────────────────────────────

    def _on_output_format_changed(self, _index: int) -> None:
        self._vm.set_field(SECTION_GUI, "md_default_template", self._output_format_combo.currentData())

    def _on_remove_numbering_changed(self, state: int) -> None:
        self._vm.set_field(SECTION_TEXT, "remove_numbering", bool(state))

    def _on_include_handwritten_numbering_changed(self, enabled: bool) -> None:
        config = self._vm.config
        cleanup = _draft_mapping(config.text.numbering_clean_rules)
        settings = _draft_mapping(cleanup.get("settings"))
        settings["include_handwritten"] = bool(enabled)
        cleanup["settings"] = settings
        self._vm.set_field(SECTION_TEXT, "numbering_clean_rules", cleanup)

    def _on_add_numbering_changed(self, state: int) -> None:
        enabled = bool(state)
        self._scheme_combo.setEnabled(enabled)
        self._vm.set_field(SECTION_TEXT, "add_numbering", enabled)

    def _on_scheme_changed(self, _index: int) -> None:
        scheme_id = self._scheme_combo.currentData()
        if not isinstance(scheme_id, str) or not scheme_id:
            return

        config = self._vm.config
        numbering_schemes = _draft_mapping(config.text.numbering_schemes)
        settings = _draft_mapping(numbering_schemes.get("settings"))
        settings["default_scheme"] = scheme_id
        numbering_schemes["settings"] = settings
        self._vm.set_field_batch(
            SECTION_TEXT,
            {
                "default_scheme": scheme_id,
                "numbering_schemes": numbering_schemes,
            },
        )

    def _on_render_mode_changed(self, _index: int) -> None:
        """Handle heading numbering render mode combo change."""
        mode = self._render_mode_combo.currentData()
        if not isinstance(mode, str) or not mode:
            return
        self._vm.set_field(SECTION_TEXT, "heading_numbering_render_mode", mode)
