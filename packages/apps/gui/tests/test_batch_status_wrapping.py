"""Keep wrapped batch status text visible at the actual list width."""

from __future__ import annotations

from pathlib import Path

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
        assert not card._typography_layout_timer.isActive()
        assert card.width() == listing.viewport().width() - 2 * listing.spacing()
        assert card.height() == item.sizeHint().height()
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
        assert [Path(path) for path in added] == [source] and rejected == []
        assert view_model.set_file_status(added[0], "failed", error_count=3)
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


def test_large_public_batch_resizes_without_recursive_layout(qapp, qtbot, tmp_path) -> None:
    from docwen_gui.i18n import get_locale, set_locale

    manager = ThemeManager.get_instance()
    previous_locale = get_locale()
    previous_theme = manager.get_current_theme()
    previous_preset = manager.get_font_size_preset()
    set_locale("de_DE")
    manager.initialize(qapp, "light")
    manager.apply_font_size_preset("large")
    sources = [tmp_path / f"Quarterly-report-{index:03d}-2026.md" for index in range(500)]
    for source in sources:
        source.write_text(f"# Actual Markdown\n\n{source.stem}\n", encoding="utf-8")
    view_model = BatchListViewModel()
    widget = BatchList(view_model=view_model)
    qtbot.addWidget(widget)

    def fits() -> None:
        cards = widget.findChildren(BatchEntryItemWidget)
        assert len(cards) == len(sources)
        listing = next(item for item in widget.findChildren(QListWidget) if item.isVisible())
        expected_width = listing.viewport().width() - 2 * listing.spacing()
        for card in cards:
            assert card.width() == expected_width
            badge = card.info_badge
            assert badge.height() >= badge.heightForWidth(badge.width())
            assert _t("components.file_drop.status.failed") in badge.text()

    try:
        widget.resize(1000, 700)
        widget.show()
        added, rejected = view_model.add_files([str(source) for source in sources])
        assert [Path(path) for path in added] == sources and rejected == []
        for path in added:
            assert view_model.set_file_status(path, "failed", error_count=3)
        # Card construction is intentionally spread across timer callbacks.
        # Finish that fixture setup before measuring each resize's convergence;
        # a busy Windows worker can still be constructing cards after 10 s.
        qtbot.waitUntil(lambda: not widget._pending_entry_widget_attachments, timeout=30000)
        qtbot.waitUntil(fits, timeout=10000)
        # With a synchronous layout per changed item, resizing the next card
        # re-enters its siblings until this real batch exceeds Python's stack.
        # pytest-qt captures exceptions raised by the actual Qt callbacks.
        for width in (600, 1000, 600):
            widget.resize(width, 700)
            qtbot.waitUntil(fits, timeout=10000)
        widget.resize(900, 700)
        view_model.clear_files()
        qtbot.waitUntil(lambda: not widget.findChildren(BatchEntryItemWidget))
    finally:
        widget.close()
        manager.apply_font_size_preset(previous_preset)
        manager.apply_theme(previous_theme)
        set_locale(previous_locale)
