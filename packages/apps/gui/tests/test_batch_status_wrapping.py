"""Keep wrapped batch status text visible at the actual list width."""

from __future__ import annotations

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QListWidget, QListWidgetItem

from docwen_gui.i18n import t as _t
from docwen_gui.styles.theme_manager import ThemeManager
from docwen_gui.view_models.batch_list_vm import BatchFileEntry
from docwen_gui.widgets.batch_list import BatchEntryItemWidget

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
