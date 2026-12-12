"""Visible batch rows. The VM owns order and entries, the view owns selection and scroll."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING

from PySide6.QtCore import (
    QAbstractListModel,
    QEvent,
    QItemSelection,
    QItemSelectionModel,
    QModelIndex,
    QPersistentModelIndex,
    QRect,
    QSize,
    Qt,
    Signal,
)
from PySide6.QtGui import QColor, QKeyEvent, QPainter
from PySide6.QtWidgets import QListView, QStyle, QStyledItemDelegate, QStyleOptionViewItem, QWidget

from docwen_gui.i18n import isolate_filename, t
from docwen_gui.styles.theme_manager import ThemeManager
from docwen_gui.styles.theme_semantics import get_status_color
from docwen_gui.styles.ui_scale import dp
from docwen_gui.view_models.batch_list_vm import format_size
from docwen_gui.widgets.elided_label import safe_tooltip_text

if TYPE_CHECKING:
    from docwen_gui.view_models.batch_list_vm import BatchFileEntry

Index = QModelIndex | QPersistentModelIndex
_ROOT = QModelIndex()


def status_label(entry: BatchFileEntry) -> str:
    return t(f"components.file_drop.status.{entry.status}", entry.status.title())


def status_text(entry: BatchFileEntry) -> str:
    status = status_label(entry)
    if entry.error_count <= 0:
        return status
    if entry.status == "failed":
        count = t("components.file_drop.batch_list.error_count", "Errors: {count}", count=entry.error_count)
    else:
        count = t("components.file_drop.batch_list.issue_count", "Issues: {count}", count=entry.error_count)
    return f"{status} · {count}"


def source_folder(path: str) -> str:
    parent = str(Path(path).parent)
    return path if parent in {"", "."} else parent


class BatchRowModel(QAbstractListModel):
    """A category's visible projection. Entries refer to the same objects as the VM."""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.entries: list[BatchFileEntry] = []
        self.rows: dict[str, int] = {}
        self.total = 0

    def rowCount(self, parent: Index = _ROOT) -> int:
        return 0 if parent.isValid() else len(self.entries)

    def data(self, index: Index, role: int = Qt.ItemDataRole.DisplayRole) -> object:
        row = index.row()
        if not index.isValid() or not 0 <= row < len(self.entries):
            return None
        entry = self.entries[row]
        if role == Qt.ItemDataRole.DisplayRole:
            return entry.file_name
        if role == Qt.ItemDataRole.UserRole:
            return entry.file_path
        if role == Qt.ItemDataRole.AccessibleTextRole:
            return f"{row + 1}. {isolate_filename(entry.file_name)} · {status_text(entry)}"
        if role in (Qt.ItemDataRole.ToolTipRole, Qt.ItemDataRole.AccessibleDescriptionRole):
            parts = [
                entry.source_preview or entry.file_path,
                f"{entry.detected_format.upper()} · {format_size(entry.size_bytes)} · {status_text(entry)}",
                entry.error_message or entry.skip_reason or entry.warning_message,
                entry.output_path,
            ]
            description = "\n".join(part for part in parts if part)
            return safe_tooltip_text(description) if role == Qt.ItemDataRole.ToolTipRole else description
        return None

    def refresh(self, path: str) -> None:
        row = self.rows.get(path)
        if row is not None:
            index = self.index(row)
            self.dataChanged.emit(index, index)

    def replace(self, entries: list[BatchFileEntry], total: int) -> None:
        self.beginResetModel()
        self.entries = entries
        self.rows = {entry.file_path: row for row, entry in enumerate(entries)}
        self.total = total
        self.endResetModel()


class BatchRowDelegate(QStyledItemDelegate):
    """Fixed-height summaries. A single shared inspector shows full text and actions."""

    def sizeHint(self, option: QStyleOptionViewItem, index: Index) -> QSize:
        # Horizontal extent is supplied by the viewport, not by the longest path.
        return QSize(1, option.fontMetrics.height() * 3 + dp(16))

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index: Index) -> None:
        model = index.model()
        if not isinstance(model, BatchRowModel) or not 0 <= index.row() < model.rowCount():
            return
        entry = model.entries[index.row()]
        palette = option.palette
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        current = bool(option.state & QStyle.StateFlag.State_HasFocus)
        rtl = option.direction == Qt.LayoutDirection.RightToLeft
        rect = option.rect.adjusted(1, 1, -1, -1)
        metrics = option.fontMetrics
        gap = dp(8)
        marker = max(dp(24), metrics.horizontalAdvance(str(model.rowCount())))
        width = max(1, rect.width() - 3 * gap - marker)
        left = rect.left() + (gap if rtl else 2 * gap + marker)
        y = rect.top() + gap
        height = metrics.height()
        fg = palette.highlightedText().color() if selected else palette.text().color()
        painter.save()
        try:
            painter.setClipRect(rect)
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(
                palette.highlight() if selected else palette.alternateBase() if hovered else palette.base()
            )
            painter.drawRoundedRect(rect, dp(6), dp(6))
            if current:
                painter.setPen(fg if selected else palette.highlight().color())
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawRoundedRect(rect.adjusted(1, 1, -1, -1), dp(5), dp(5))

            painter.setFont(option.font)
            painter.setPen(fg)
            marker_x = rect.right() - gap - marker if rtl else rect.left() + gap
            painter.drawText(QRect(marker_x, y, marker, height), Qt.AlignmentFlag.AlignCenter, str(index.row() + 1))
            alignment = (
                Qt.AlignmentFlag.AlignVCenter
                | Qt.AlignmentFlag.AlignAbsolute
                | (Qt.AlignmentFlag.AlignRight if rtl else Qt.AlignmentFlag.AlignLeft)
            )
            detail = entry.source_preview if not entry.source_location_available else source_folder(entry.file_path)
            lines = (
                (entry.file_name, Qt.TextElideMode.ElideMiddle),
                (detail, Qt.TextElideMode.ElideMiddle),
                (
                    f"{status_text(entry)} · {entry.detected_format.upper()} · {format_size(entry.size_bytes)}",
                    Qt.TextElideMode.ElideRight,
                ),
            )
            for line, (text, mode) in enumerate(lines):
                if line == 2 and not selected and entry.status != "pending":
                    painter.setPen(
                        QColor(get_status_color(entry.status, ThemeManager.get_instance().get_current_theme()))
                    )
                plain = text.replace("\r", " ").replace("\n", " ")
                painter.drawText(
                    QRect(left, y + line * height, width, height), alignment, metrics.elidedText(plain, mode, width)
                )
        finally:
            painter.restore()


class BatchListView(QListView):
    move_requested = Signal(int)
    remove_requested = Signal()
    menu_requested = Signal()

    def __init__(self, category: str, parent: QWidget) -> None:
        super().__init__(parent)
        self.setObjectName("batchListWidget")
        self.setProperty("batchCategory", category)
        self.projection = BatchRowModel(self)
        self.setModel(self.projection)
        self.setItemDelegate(BatchRowDelegate(self))
        self.setUniformItemSizes(True)
        self.setSelectionMode(QListView.SelectionMode.ExtendedSelection)
        self.setVerticalScrollMode(QListView.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setFrameShape(QListView.Shape.NoFrame)
        self.setMouseTracking(True)

    @staticmethod
    def _activate_key(event: QKeyEvent) -> bool:
        return event.key() in (Qt.Key.Key_Enter, Qt.Key.Key_Return) and event.modifiers() in (
            Qt.KeyboardModifier.NoModifier,
            Qt.KeyboardModifier.KeypadModifier,
        )

    def event(self, event: QEvent) -> bool:
        # The main window binds bare Return to conversion. When the list has
        # focus Return must activate the row, while Ctrl+Return stays global.
        if event.type() == QEvent.Type.ShortcutOverride and isinstance(event, QKeyEvent) and self._activate_key(event):
            event.accept()
            return True
        return super().event(event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        key = event.key()
        modifiers = event.modifiers()
        if self._activate_key(event):
            if self.currentIndex().isValid() and not event.isAutoRepeat():
                self.activated.emit(self.currentIndex())
        elif modifiers == Qt.KeyboardModifier.ControlModifier and key in (Qt.Key.Key_Up, Qt.Key.Key_Down):
            self.move_requested.emit(-1 if key == Qt.Key.Key_Up else 1)
        elif modifiers == Qt.KeyboardModifier.NoModifier and key == Qt.Key.Key_Delete:
            if not event.isAutoRepeat():
                self.remove_requested.emit()
        elif key == Qt.Key.Key_Menu or (modifiers == Qt.KeyboardModifier.ShiftModifier and key == Qt.Key.Key_F10):
            self.menu_requested.emit()
        else:
            super().keyPressEvent(event)
            return
        event.accept()

    def current_path(self) -> str | None:
        return self.currentIndex().data(Qt.ItemDataRole.UserRole)

    def selected_paths(self) -> list[str]:
        return [i.data(Qt.ItemDataRole.UserRole) for i in sorted(self.selectedIndexes(), key=lambda i: i.row())]

    def project(self, entries: list[BatchFileEntry], total: int) -> None:
        """Reset one category and restore surviving selections by identity, never by ordinal."""
        model = self.projection
        if len(entries) == model.rowCount() and all(
            old is new for old, new in zip(model.entries, entries, strict=True)
        ):
            model.total = total
            return
        current = self.current_path()
        selected = self.selected_paths()
        old_row = self.currentIndex().row()
        scroll = self.verticalScrollBar()
        position = scroll.value()
        anchor = self.indexAt(self.viewport().rect().topLeft())
        anchor_path = anchor.data(Qt.ItemDataRole.UserRole)
        top = self.visualRect(anchor).top() if anchor.isValid() else 0
        was_visible = self.viewport().rect().intersects(self.visualRect(self.currentIndex()))
        model.replace(entries, total)
        if not entries:
            return
        survivors = sorted(model.rows[path] for path in selected if path in model.rows)
        fallback = survivors[0] if survivors else min(max(old_row, 0), len(entries) - 1)
        row = model.rows.get(current, fallback) if current else fallback
        index = model.index(row)
        selection = self.selectionModel()
        selection.setCurrentIndex(index, QItemSelectionModel.SelectionFlag.NoUpdate)
        if not survivors and (selected or current is None or current not in model.rows):
            survivors = [row]
        ranges = QItemSelection()
        start = 0
        for i, r in enumerate(survivors):
            if not i or survivors[i - 1] != r - 1:
                start = r
            if i + 1 == len(survivors) or survivors[i + 1] != r + 1:
                ranges.select(model.index(start), model.index(r))
        selection.select(ranges, QItemSelectionModel.SelectionFlag.ClearAndSelect)
        if anchor_path in model.rows:
            self.scrollTo(model.index(model.rows[anchor_path]), QListView.ScrollHint.PositionAtTop)
            scroll.setValue(scroll.value() - top)
        else:
            scroll.setValue(position)
        if was_visible and not self.viewport().rect().intersects(self.visualRect(index)):
            self.scrollTo(index)
