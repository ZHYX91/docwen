"""Keep wrapped batch status text visible at the actual list width."""

from __future__ import annotations

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QListWidget, QListWidgetItem

from docwen_gui.i18n import t as _t
from docwen_gui.styles.theme_manager import ThemeManager
from docwen_gui.view_models.batch_list_vm import BatchFileEntry, BatchListViewModel
from docwen_gui.widgets.batch_list import BatchEntryItemWidget, BatchList

pytestmark = pytest.mark.gui


@pytest.mark.parametrize("locale", ["zh_CN", "en_US", "de_DE"])
@pytest.mark.parametrize("status", ["completed", "failed"])
def test_wrapped_status_stays_readable_as_batch_list_resizes(qapp, qtbot, locale, status) -> None:
    from docwen_gui.i18n import get_locale, set_locale

    manager = ThemeManager.get_instance()
    previous_locale = get_locale()
    previous_theme = manager.get_current_theme()
    previous_preset = manager.get_font_size_preset()
    set_locale(locale)
    manager.initialize(qapp, "light")
    manager.apply_font_size_preset("default")
    entry = BatchFileEntry(
        file_path="/example/sample.md",
        file_name="sample.md",
        detected_format="markdown",
        workflow_category="markdown",
        size_bytes=24,
        status=status,
        output_path="/example/result.docx" if status == "completed" else None,
        error_count=3 if status == "failed" else 0,
    )
    listing = QListWidget()
    qtbot.addWidget(listing)
    listing.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    item = QListWidgetItem(listing)
    card = BatchEntryItemWidget(entry)
    listing.setItemWidget(item, card)
    card.bind_list_item(listing, item)
    badge = card.info_badge

    def fits() -> None:
        # Measure the visible label at its actual wrapping width, rather
        # than merely checking the card's larger outer size hint.
        assert card.width() == listing.viewport().width() - 2 * listing.spacing()
        assert badge.height() >= badge.heightForWidth(badge.width())
        parent = badge.parentWidget()
        assert parent is not None
        assert parent.rect().contains(badge.geometry())
        assert _t(f"components.file_drop.status.{status}") in badge.text()

    try:
        listing.resize(600, 700)
        listing.show()
        qtbot.waitUntil(fits)
        wide_height = card.height()
        for width in (240, 360, 600):
            listing.resize(width, 700)
            qtbot.waitUntil(lambda width=width: listing.width() == width)
            qtbot.waitUntil(fits)
        qtbot.waitUntil(lambda: card.height() == wide_height)
    finally:
        listing.close()
        manager.apply_font_size_preset(previous_preset)
        manager.apply_theme(previous_theme)
        set_locale(previous_locale)


@pytest.mark.parametrize("locale", ["en_US", "de_DE", "ar_SA"])
@pytest.mark.parametrize("theme", ["light", "dark"])
@pytest.mark.parametrize("font_size", ["default", "large"])
def test_public_batch_rows_follow_viewport_resizing(qapp, qtbot, tmp_path, locale, theme, font_size) -> None:
    from docwen_gui.i18n import get_locale, set_locale

    manager = ThemeManager.get_instance()
    previous_locale = get_locale()
    previous_theme = manager.get_current_theme()
    previous_preset = manager.get_font_size_preset()
    previous_direction = qapp.layoutDirection()
    set_locale(locale)
    qapp.setLayoutDirection(Qt.LayoutDirection.RightToLeft if locale == "ar_SA" else Qt.LayoutDirection.LeftToRight)
    manager.initialize(qapp, theme)
    manager.apply_font_size_preset(font_size)
    source = tmp_path / "Quarterly-report-2026.md"
    source.write_text("# First witness\n\nActual Markdown input.\n", encoding="utf-8")
    view_model = BatchListViewModel()
    widget = BatchList(view_model=view_model)
    qtbot.addWidget(widget)

    def fits() -> None:
        cards = widget.findChildren(BatchEntryItemWidget)
        assert len(cards) == 1
        card = cards[0]
        listing = next(item for item in widget.findChildren(QListWidget) if item.isVisible())
        assert card.width() == listing.viewport().width() - 2 * listing.spacing()
        badge = card.info_badge
        assert badge.isVisible()
        assert badge.height() >= badge.heightForWidth(badge.width())
        assert badge.mapTo(card, badge.rect().topLeft()).x() >= 0
        assert badge.mapTo(card, badge.rect().bottomRight()).x() < card.width()
        assert _t("components.file_drop.status.failed") in badge.text()

    try:
        added, rejected = view_model.add_files([str(source)])
        assert added == [str(source)] and rejected == []
        assert view_model.set_file_status(str(source), "failed", error_count=3)
        widget.resize(900, 550)
        widget.show()
        qtbot.waitUntil(fits)
        for width in (600, 520, 900):
            widget.resize(width, 550)
            qtbot.waitUntil(fits)
    finally:
        widget.close()
        manager.apply_font_size_preset(previous_preset)
        manager.apply_theme(previous_theme)
        set_locale(previous_locale)
        qapp.setLayoutDirection(previous_direction)
