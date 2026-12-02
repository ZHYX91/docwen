"""Focused tests split from test_numbering_editors_and_batch_dialog.py."""

from __future__ import annotations

import pytest

from ._numbering_editors_and_batch_dialog_support import (
    QApplication,
)

pytestmark = pytest.mark.gui


class TestTextTabButtonLabels:
    """Verify the TextTab editor buttons are properly labeled and connected."""

    @pytest.mark.parametrize("locale", ["en_US", "de_DE", "ar_SA"])
    @pytest.mark.parametrize("page_kind", ["text", "document"])
    def test_shared_handwritten_label_wraps_without_clipping_at_narrow_width(
        self, qapp: QApplication, qtbot, locale: str, page_kind: str
    ) -> None:
        from PySide6.QtCore import Qt
        from PySide6.QtTest import QTest
        from PySide6.QtWidgets import QCheckBox, QStyle

        from docwen_gui.i18n import get_locale, set_locale
        from docwen_gui.models.settings_config import SettingsConfig
        from docwen_gui.view_models.settings_vm import SettingsViewModel
        from docwen_gui.widgets.settings.document_tab import DocumentTab
        from docwen_gui.widgets.settings.text_tab import TextTab

        previous_locale = get_locale()
        set_locale(locale)
        tab = (TextTab if page_kind == "text" else DocumentTab)(SettingsViewModel(config=SettingsConfig()))
        try:
            tab.setLayoutDirection(
                Qt.LayoutDirection.RightToLeft if locale == "ar_SA" else Qt.LayoutDirection.LeftToRight
            )
            tab.resize(320, 600)
            checkbox = tab._numbering_editors.include_handwritten_checkbox
            # A prior composed-app test can leave its global font stylesheet
            # active. Override only this stress-test font at the widget boundary
            # so Qt polishing cannot silently reset 20 pt to the app default.
            checkbox.setStyleSheet("font-size: 20pt;")
            tab.show()
            QTest.qWait(50)
            tab._scroll_area.ensureWidgetVisible(checkbox)
            qapp.processEvents()
            qtbot.waitUntil(
                lambda: (
                    checkbox.height()
                    >= checkbox.fontMetrics().lineSpacing() * len(QCheckBox.text(checkbox).splitlines())
                ),
                timeout=3000,
            )

            rendered = QCheckBox.text(checkbox)
            lines = rendered.splitlines()
            assert checkbox.font().pointSizeF() == 20
            assert len(lines) > 1, (
                "a long translated label must wrap in the real layout; "
                f"font={checkbox.font().toString()}, width={checkbox.width()}, "
                f"text_width={checkbox.fontMetrics().horizontalAdvance(checkbox.text())}"
            )
            assert "".join(rendered.split()) == "".join(checkbox.text().split())
            inset = checkbox.style().pixelMetric(QStyle.PixelMetric.PM_IndicatorWidth, None, checkbox)
            inset += checkbox.style().pixelMetric(QStyle.PixelMetric.PM_CheckBoxLabelSpacing, None, checkbox)
            assert all(checkbox.fontMetrics().horizontalAdvance(line) <= checkbox.width() - inset for line in lines)
            assert checkbox.height() >= checkbox.fontMetrics().lineSpacing() * len(lines)
            assert checkbox.width() <= tab._scroll_area.viewport().width()
            narrow_height = checkbox.height()
            tab.resize(1300, 600)
            qtbot.waitUntil(lambda: QCheckBox.text(checkbox) == checkbox.text(), timeout=3000)
            qtbot.waitUntil(lambda: checkbox.height() < narrow_height, timeout=3000)
        finally:
            tab.close()
            set_locale(previous_locale)

    def test_editor_buttons_and_cleanup_toggle_have_i18n_labels(self, qapp: QApplication) -> None:
        """Shared numbering controls use localized labels, not hardcoded English."""
        from PySide6.QtWidgets import QCheckBox, QPushButton

        from docwen_gui.i18n import get_locale, set_locale, t
        from docwen_gui.models.settings_config import SettingsConfig
        from docwen_gui.view_models.settings_vm import SettingsViewModel
        from docwen_gui.widgets.settings.text_tab import TextTab

        previous_locale = get_locale()
        set_locale("zh_CN")
        try:
            tab = TextTab(SettingsViewModel(config=SettingsConfig()))
            button_labels = {button.text() for button in tab.findChildren(QPushButton)}
            checkbox_labels = {checkbox.text() for checkbox in tab.findChildren(QCheckBox)}
            add_label = t("settings.text.edit_numbering_add")
            handwritten_label = t("settings.text.include_handwritten_numbering")

            assert add_label == "编辑小标题序号新增方案"
            assert add_label in button_labels
            assert handwritten_label in checkbox_labels
            assert "Edit Numbering Addition Schemes" not in button_labels
            assert "Edit Numbering Removal Rules" not in button_labels
        finally:
            set_locale(previous_locale)

    def test_text_tab_scheme_combo_uses_view_model_ids(self, qapp: QApplication) -> None:
        """TextTab must project its injected ViewModel source, not a global loader."""
        from docwen_gui.models.settings_config import SettingsConfig
        from docwen_gui.view_models.settings_vm import SettingsViewModel
        from docwen_gui.widgets.settings.text_tab import TextTab

        config = SettingsConfig()
        config.text.numbering_schemes = {
            "settings": {"default_scheme": "first", "order": ["first", "second"]},
            "schemes": {
                "first": {"name": "First"},
                "second": {"name": "Second"},
            },
        }
        vm = SettingsViewModel(config=config)
        tab = TextTab(vm)

        combo = tab._scheme_combo
        values = [combo.itemData(i) for i in range(combo.count())]
        assert values == ["first", "second"]

    def test_text_tab_scheme_combo_rebuilds_from_updated_view_model(self, qapp: QApplication) -> None:
        """A reconciled editor source should rebuild the combo from current draft data."""
        from docwen_gui.models.settings_config import SettingsConfig
        from docwen_gui.view_models.settings_vm import SettingsViewModel
        from docwen_gui.widgets.settings.text_tab import TextTab

        config = SettingsConfig()
        config.text.numbering_schemes = {
            "settings": {"default_scheme": "custom_one", "order": ["custom_one", "custom_two"]},
            "schemes": {
                "custom_one": {"name": "Custom One"},
                "custom_two": {"name": "Custom Two"},
            },
        }
        vm = SettingsViewModel(config=config)
        tab = TextTab(vm)

        vm.set_field(
            "text",
            "numbering_schemes",
            {
                "settings": {"default_scheme": "custom_three", "order": ["custom_three"]},
                "schemes": {"custom_three": {"name": "Custom Three"}},
            },
        )
        tab.reload_from_config()

        combo = tab._scheme_combo
        assert [combo.itemData(i) for i in range(combo.count())] == ["custom_three"]
