"""Rendered captions and native interaction for narrow settings actions."""

from __future__ import annotations

import pytest

pytestmark = pytest.mark.gui


@pytest.mark.parametrize(
    "caption,rtl",
    [
        ("Hinzufügeschemata bearbeiten", False),
        ("Aktualisieren", False),
        ("إزالة الترقيم الشائع المُدخل يدويًا أيضًا", True),
    ],
)
@pytest.mark.parametrize("theme", ["light", "dark"])
def test_action_paints_complete_caption_inside_styled_contents(
    qapp, qtbot, monkeypatch, caption: str, rtl: bool, theme: str
) -> None:
    from PySide6.QtCore import QRect, Qt
    from PySide6.QtGui import QAccessible
    from PySide6.QtWidgets import QDialog, QStyle, QStyleOptionButton, QStylePainter, QVBoxLayout

    from docwen_gui.styles.settings import build_settings_stylesheet
    from docwen_gui.widgets import action_button

    painted = []

    class RecordingPainter(QStylePainter):
        def drawItemText(self, rect, flags, palette, enabled, text, role):
            painted.append((QRect(rect), flags, text))
            return super().drawItemText(rect, flags, palette, enabled, text, role)

    # Observe the actual native paint call and still paint to the real widget.
    monkeypatch.setattr(action_button, "QStylePainter", RecordingPainter)
    dialog = QDialog()
    qtbot.addWidget(dialog)
    dialog.setLayoutDirection(Qt.LayoutDirection.RightToLeft if rtl else Qt.LayoutDirection.LeftToRight)
    dialog.setStyleSheet(build_settings_stylesheet(theme) + "QPushButton { font-size: 20pt; padding: 8px 19px; }")
    layout = QVBoxLayout(dialog)
    button = action_button.ActionButton(caption, dialog)
    button.setAutoDefault(True)
    layout.addWidget(button)
    dialog.resize(170, 300)
    dialog.show()
    qapp.processEvents()
    button.grab()
    assert painted, "fixture must exercise the actual wrapped paint branch"
    rect, flags, rendered = painted[-1]
    assert button.font().pointSizeF() == 20
    assert "".join(rendered.split()) == "".join(caption.split())
    metrics = button.fontMetrics()
    assert metrics.horizontalAdvance(caption) > rect.width(), "fixture must require wrapping"
    painted_bounds = metrics.boundingRect(rect, flags, rendered)
    assert painted_bounds.width() <= rect.width()
    assert painted_bounds.height() <= rect.height()
    assert painted_bounds.height() > metrics.height()
    assert button.text() == caption
    accessible = QAccessible.queryAccessibleInterface(button)
    assert accessible is not None
    assert accessible.text(QAccessible.Text.Name) == caption

    button.setFocus()
    qtbot.waitUntil(button.hasFocus)
    for key in [Qt.Key.Key_Space, Qt.Key.Key_Return]:
        with qtbot.waitSignal(button.clicked):
            qtbot.keyClick(button, key)
    narrow_height = button.minimumHeight()
    dialog.resize(1000, 300)
    qtbot.waitUntil(lambda: button.minimumHeight() < narrow_height)
    option = QStyleOptionButton()
    button.initStyleOption(option)
    contents = button.style().subElementRect(QStyle.SubElement.SE_PushButtonContents, option, button)
    assert metrics.horizontalAdvance(caption) <= contents.width()
    painted.clear()
    button.grab()
    assert not painted, "the widened caption uses normal native single-line painting"
    qtbot.keyClick(button, Qt.Key.Key_Escape)
    qtbot.waitUntil(lambda: not dialog.isVisible())


@pytest.mark.parametrize("locale", ["en_US", "de_DE", "ar_SA"])
@pytest.mark.parametrize("page_kind", ["text", "document"])
def test_numbering_action_keyboard_cancel_returns_focus_and_keeps_draft(
    qapp, qtbot, locale: str, page_kind: str
) -> None:
    from PySide6.QtCore import Qt, QTimer
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QDialog, QVBoxLayout

    from docwen_gui.i18n import get_locale, set_locale
    from docwen_gui.models.settings_config import SettingsConfig
    from docwen_gui.view_models.settings_vm import SettingsViewModel
    from docwen_gui.widgets.settings.document_tab import DocumentTab
    from docwen_gui.widgets.settings.text_tab import TextTab

    previous = get_locale()
    set_locale(locale)
    try:
        dialog = QDialog()
        qtbot.addWidget(dialog)
        dialog.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if locale == "ar_SA" else Qt.LayoutDirection.LeftToRight
        )
        layout = QVBoxLayout(dialog)
        vm = SettingsViewModel(config=SettingsConfig())
        page = (TextTab if page_kind == "text" else DocumentTab)(vm)
        layout.addWidget(page)
        dialog.resize(400, 800)
        dialog.show()
        checkbox = page._numbering_editors.include_handwritten_checkbox
        checkbox.setChecked(True)
        button = page._numbering_editors.add_button
        page._scroll_area.ensureWidgetVisible(button)
        qapp.processEvents()
        button.setFocus()
        qtbot.waitUntil(button.hasFocus)
        for key in [Qt.Key.Key_Space, Qt.Key.Key_Return]:
            opened = []

            def cancel_editor(opened=opened):
                editor = qapp.activeModalWidget()
                opened.append(type(editor).__name__)
                if editor is not None:
                    QTest.keyClick(editor, Qt.Key.Key_Escape)

            QTimer.singleShot(100, cancel_editor)
            qtbot.keyClick(button, key)
            assert opened == ["NumberingAddDialog"]
            assert dialog.focusWidget() is button
            # The offscreen backend does not reactivate a native parent after
            # closing a modal window; its remembered focus must still be correct.
            dialog.activateWindow()
            qtbot.waitUntil(button.hasFocus)
            assert dialog.isVisible()
            assert checkbox.isChecked()
            assert vm.config.text.numbering_clean_rules["settings"]["include_handwritten"] is True
    finally:
        set_locale(previous)


@pytest.mark.parametrize("locale", ["en_US", "de_DE", "ar_SA"])
def test_reset_actions_keep_complete_captions_in_narrow_dialog(qapp, qtbot, monkeypatch, locale: str) -> None:
    from PySide6.QtCore import QRect, Qt
    from PySide6.QtWidgets import QPushButton, QStyle, QStyleOptionButton, QStylePainter

    from docwen_gui.i18n import get_locale, set_locale
    from docwen_gui.styles.settings import build_settings_stylesheet
    from docwen_gui.view_models.settings_vm import SettingsViewModel
    from docwen_gui.widgets import action_button
    from docwen_gui.widgets.settings.dialog import SettingsDialog

    painted = {}

    class RecordingPainter(QStylePainter):
        def __init__(self, widget):
            super().__init__(widget)
            self.target = widget

        def drawItemText(self, rect, flags, palette, enabled, text, role):
            painted[self.target] = (QRect(rect), flags, text)
            return super().drawItemText(rect, flags, palette, enabled, text, role)

    monkeypatch.setattr(action_button, "QStylePainter", RecordingPainter)
    previous = get_locale()
    set_locale(locale)
    try:
        dialog = SettingsDialog(view_model=SettingsViewModel())
        qtbot.addWidget(dialog)
        dialog.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if locale == "ar_SA" else Qt.LayoutDirection.LeftToRight
        )
        dialog.setStyleSheet(build_settings_stylesheet("dark") + "QPushButton { font-size: 20pt; }")
        dialog.resize(400, 800)
        dialog.show()
        qapp.processEvents()
        for name in ["settingsResetTabButton", "settingsResetAllButton"]:
            button = dialog.findChild(QPushButton, name)
            assert button is not None and button.font().pointSizeF() == 20
            button.grab()
            option = QStyleOptionButton()
            button.initStyleOption(option)
            contents = button.style().subElementRect(QStyle.SubElement.SE_PushButtonContents, option, button)
            rect, flags, caption = painted.get(button, (contents, Qt.AlignmentFlag.AlignCenter, button.text()))
            bounds = button.fontMetrics().boundingRect(rect, flags, caption)
            assert bounds.width() <= rect.width()
            assert bounds.height() <= rect.height()
            assert "".join(caption.split()) == "".join(button.text().split())
            assert dialog.rect().contains(button.mapTo(dialog, button.rect().bottomRight()))
    finally:
        set_locale(previous)
