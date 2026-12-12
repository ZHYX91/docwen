"""Category views with virtual batch rows and one shared file inspector."""

from __future__ import annotations

import contextlib
from typing import TYPE_CHECKING
from typing import cast as _cast

from PySide6.QtCore import (
    QEvent,
    QModelIndex,
    QPoint,
    QRect,
    QSignalBlocker,
    QSize,
    Qt,
    QTimer,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import (
    QActionGroup,
    QIcon,
    QKeyEvent,
)
from PySide6.QtWidgets import (
    QApplication,
    QBoxLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLayout,
    QLayoutItem,
    QMenu,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from docwen_gui.file_admission_i18n import render_file_format_notice, render_remaining_file_warnings
from docwen_gui.font_utils import DEFAULT_FONT_SIZE, resolve_font_size_preset
from docwen_gui.i18n import t as _t
from docwen_gui.resources import set_action_icon
from docwen_gui.styles.design_tokens import Sizing
from docwen_gui.styles.theme_semantics import apply_theme_class
from docwen_gui.styles.ui_scale import dp, set_metric
from docwen_gui.widgets.value_controls import ScrollSafeComboBox

from ..view_models.batch_list_vm import CATEGORY_ORDER as _CATEGORY_ORDER
from ..view_models.batch_list_vm import format_size as _format_size
from .batch_rows import BatchListView, status_label, status_text
from .batch_rows import source_folder as _source_path_text
from .elided_label import MiddleElidedLabel, safe_tooltip_text
from .location_button import LocationButton
from .output_file_row import OutputFileRow
from .panel_card import WrappingLabel
from .warning_badge import WarningBadge

if TYPE_CHECKING:
    from ..view_models.batch_list_vm import BatchFileEntry, BatchListViewModel


# ── Design constants ───────────────────────────────────────────────────

_SPACING_XS = 4
_SPACING_SM = 8
_BATCH_ENTRY_COMPACT_WIDTH_THRESHOLD = 400

# ── SVG icon helper ────────────────────────────────────────────────────


def _load_status_icon(status: str) -> QIcon:
    """Load a status icon (16x16) recolored with the theme-aware semantic color."""
    asset_names = {
        "processing": "sync.svg",
        "completed": "complete.svg",
        "skipped": "skip.svg",
        "failed": "error.svg",
        "cancelled": "skip.svg",
    }
    if status == "pending":
        return QIcon()
    asset = asset_names.get(status)
    if asset is None:
        return QIcon()
    from docwen_gui.resources import load_svg_icon
    from docwen_gui.styles.theme_manager import ThemeManager
    from docwen_gui.styles.theme_semantics import get_status_color

    theme_name = ThemeManager.get_instance().get_current_theme()
    icon = load_svg_icon(asset, color=get_status_color(status, theme_name))
    return icon if icon is not None else QIcon()


def _soft_wrap_filename(file_name: str) -> str:
    """Add invisible wrap opportunities after common filename separators."""
    return "".join(f"{char}\u200b" if char in {"-", "_"} else char for char in file_name)


def _filter_option_label(filter_key: str, fallback: str) -> str:
    """Return the localized display label for a status filter."""
    if filter_key == "all":
        return _t("components.file_drop.batch_list.filter_all", fallback)
    status_fallback = _t(f"components.file_drop.status.{filter_key}", fallback)
    return _t(f"components.file_drop.batch_list.filter_{filter_key}", status_fallback)


def _sort_option_label(sort_key: str) -> str:
    """Return the localized display label for a sort option."""
    labels = {
        "custom": _t("components.file_drop.batch_list.sort_custom", "Custom order"),
        "name": _t("components.file_drop.batch_list.sort_name", "File name"),
        "type": _t("components.file_drop.batch_list.sort_type", "Type"),
        "size": _t("components.file_drop.batch_list.sort_size", "Size"),
        "mtime": _t("components.file_drop.batch_list.sort_mtime", "Modified time"),
    }
    return labels.get(sort_key, labels["custom"])


class _InteractivePathLabel(WrappingLabel):
    """Keyboard-accessible file label with open and copy-path affordances."""

    activated = Signal()

    def __init__(self, text: str, file_path: str, parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self._file_path = file_path
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def set_file_path(self, file_path: str) -> None:
        self._file_path = file_path

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self.rect().contains(event.position().toPoint()):
            self.activated.emit()
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in {Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space}:
            self.activated.emit()
            event.accept()
            return
        super().keyPressEvent(event)

    def contextMenuEvent(self, event) -> None:
        menu = self._create_context_menu()
        menu.exec(event.globalPos())
        event.accept()

    def _create_context_menu(self) -> QMenu:
        menu = QMenu(self)
        copy_action = menu.addAction(_t("info_area.copy_path", "Copy Path"))
        set_action_icon(copy_action, "copy.svg")
        copy_action.triggered.connect(self._copy_path_to_clipboard)
        return menu

    def _copy_path_to_clipboard(self) -> None:
        QApplication.clipboard().setText(self._file_path)


# ── WrapRowLayout ──────────────────────────────────────────────────────


class WrapRowLayout(QLayout):
    """Lightweight flow layout for badge wrapping in narrow mode."""

    def __init__(self, parent: QWidget | None = None, *, spacing: int = _SPACING_XS):
        super().__init__(parent)
        self._items: list[QLayoutItem] = []
        self.setContentsMargins(0, 0, 0, 0)
        set_metric(self, "setSpacing", spacing)

    def addItem(self, item: QLayoutItem) -> None:
        self._items.append(item)

    def count(self) -> int:
        return len(self._items)

    def itemAt(self, index: int) -> QLayoutItem | None:
        if 0 <= index < len(self._items):
            return self._items[index]
        return None

    def takeAt(self, index: int) -> QLayoutItem | None:
        if 0 <= index < len(self._items):
            return self._items.pop(index)
        return None

    def expandingDirections(self) -> Qt.Orientation:
        return Qt.Orientation(0)

    def hasHeightForWidth(self) -> bool:
        return True

    def heightForWidth(self, width: int) -> int:
        return self._do_layout(QRect(0, 0, max(0, width), 0), test_only=True)

    def setGeometry(self, rect: QRect) -> None:
        super().setGeometry(rect)
        self._do_layout(rect, test_only=False)

    def sizeHint(self) -> QSize:
        return self.minimumSize()

    def minimumSize(self) -> QSize:
        size = QSize()
        for item in self._items:
            hint = item.minimumSize()
            size = size.expandedTo(hint)
        margins = self.contentsMargins()
        size += QSize(margins.left() + margins.right(), margins.top() + margins.bottom())
        return size

    def _do_layout(self, rect: QRect, *, test_only: bool) -> int:
        margins = self.contentsMargins()
        effective_rect = rect.adjusted(margins.left(), margins.top(), -margins.right(), -margins.bottom())
        x = effective_rect.x()
        y = effective_rect.y()
        line_height = 0
        max_right = effective_rect.right()
        spacing = self.spacing()

        for item in self._items:
            if item.isEmpty():
                continue
            hint = item.sizeHint()
            width = min(hint.width(), max(0, effective_rect.width()))
            height = item.heightForWidth(width) if item.hasHeightForWidth() else hint.height()
            hint = QSize(width, height)
            next_x = x + hint.width()
            if line_height > 0 and next_x > max_right + 1:
                x = effective_rect.x()
                y += line_height + spacing
                next_x = x + hint.width()
                line_height = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), hint))
            x = next_x + spacing
            line_height = max(line_height, hint.height())

        used_height = y - effective_rect.y() + line_height
        return used_height + margins.top() + margins.bottom()


# ── BatchEntryItemWidget ───────────────────────────────────────────────


class BatchEntryItemWidget(QWidget):
    """A single file entry card within the batch list.

    Layout (top to bottom):
      1. header_row: sequence/status marker + name_label + info_badge
      2. badge_strip: warning badges (WrapRowLayout)
      3. body_section:
         - path_row: source directory (always visible, middle-elided)
         - detail_row: detail text (visible on selected/current/hovered)
         - output_row: primary output, count badge, and location action
      4. actions_row: primary/reset/remove buttons

    Visibility rules (matches old behavior):
      - detail_row: visible when (selected OR current OR hovered) AND has content
      - reset_button/remove_button: visible when hovered and applicable
      - actions_row: visible when any action button is visible
      - body_section: visible while the source path or detail row is visible
    """

    action_requested = Signal(str, str)  # action_key, file_path

    _COMPACT_WIDTH_THRESHOLD = _BATCH_ENTRY_COMPACT_WIDTH_THRESHOLD

    def __init__(
        self,
        entry: BatchFileEntry,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._entry = entry
        self._sequence_number: int | None = None
        self._is_hovered = False
        self._is_selected = False
        self._is_current = False
        self._is_compact = False
        self._status_badge_pulse: QVariantAnimation | None = None
        self._status_badge_pulse_base_size: float | None = None
        self._typography_layout_timer = QTimer(self)
        self._typography_layout_timer.setSingleShot(True)
        self._typography_layout_timer.timeout.connect(self._sync_typography_layout)
        self._secondary_action_visibility: dict[str, bool] = {
            "reset": False,
            "remove": False,
        }

        self.setObjectName("batchEntryCard")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setMouseTracking(True)

        self._build_ui()
        self._apply_entry(entry)
        self._apply_visibility_for_state()

    def _build_ui(self) -> None:
        """Construct the widget layout tree."""
        root = QVBoxLayout(self)
        set_metric(root, "setContentsMargins", _SPACING_SM, _SPACING_SM, _SPACING_SM, _SPACING_SM)
        set_metric(root, "setSpacing", _SPACING_SM)

        # ── Header row ─────────────────────────────────────────────
        header_row = QWidget(self)
        header_row.setObjectName("batchHeaderRow")
        self._header_layout = QGridLayout(header_row)
        self._header_layout.setContentsMargins(0, 0, 0, 0)
        set_metric(self._header_layout, "setSpacing", _SPACING_XS)
        # Let the grid use its height-for-width allocation; top-align its
        # individual items without capping the layout at its flat size hint.

        self.status_button = QToolButton(header_row)
        self.status_button.setObjectName("batchEntryStatusIcon")
        set_metric(self.status_button, "setFixedSize", Sizing.CONTROL_HEIGHT, Sizing.CONTROL_HEIGHT)
        set_metric(self.status_button, "setIconSize", QSize(16, 16))
        self.status_button.setAutoRaise(True)
        self.status_button.clicked.connect(self._activate_status)
        self._header_layout.addWidget(self.status_button, 0, 0, Qt.AlignmentFlag.AlignTop)

        self.name_label = _InteractivePathLabel(
            self._entry.file_name,
            self._entry.file_path,
            header_row,
        )
        self.name_label.setTextFormat(Qt.TextFormat.PlainText)
        self.name_label.setObjectName("batchEntryName")
        self.name_label.setStyleSheet("font-weight: bold;")
        self.name_label.setWordWrap(True)
        self.name_label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.name_label.activated.connect(
            lambda: self.action_requested.emit("open_source_location", self._entry.file_path),
        )
        self._header_layout.addWidget(self.name_label, 0, 1)
        self._header_layout.setColumnStretch(1, 1)

        self.info_badge = QLabel(header_row)
        self.info_badge.setObjectName("batchInfoBadge")
        self.info_badge.setTextFormat(Qt.TextFormat.PlainText)
        self.info_badge.setWordWrap(True)
        self._header_layout.addWidget(self.info_badge, 0, 2, Qt.AlignmentFlag.AlignTop)

        root.addWidget(header_row)

        # ── Badge strip ────────────────────────────────────────────
        self.badge_strip = QWidget(self)
        self.badge_strip.setObjectName("batchBadgeRow")
        self._badge_strip_layout = WrapRowLayout(self.badge_strip, spacing=dp(_SPACING_XS))
        self.format_notice_badge = WarningBadge(self.badge_strip)
        self.format_notice_badge.setObjectName("batchFormatNotice")
        self.format_notice_badge.setTextFormat(Qt.TextFormat.PlainText)
        self.format_notice_badge.setWordWrap(True)
        self.format_notice_badge.setVisible(False)
        self._badge_strip_layout.addWidget(self.format_notice_badge)
        root.addWidget(self.badge_strip)

        # ── Body section ───────────────────────────────────────────
        self.body_section = QWidget(self)
        self.body_section.setObjectName("batchBodySection")
        body_layout = QVBoxLayout(self.body_section)
        set_metric(body_layout, "setContentsMargins", 0, _SPACING_SM, 0, 0)
        set_metric(body_layout, "setSpacing", _SPACING_XS)

        # path_row
        self.path_row = self._create_body_row(
            "",
            "",
            value_object_name="batchPathLabel",
            elide_middle=True,
        )
        self.open_location_button = LocationButton(self.path_row, label=_t("file_locations.input"))
        self.open_location_button.clicked.connect(
            lambda: self.action_requested.emit("open_source_location", self._entry.file_path)
        )
        _cast(QBoxLayout, self.path_row.layout()).addWidget(self.open_location_button)
        body_layout.addWidget(self.path_row)
        # detail_row
        self.detail_row = self._create_body_row("", "", value_object_name="batchDetailLabel")
        body_layout.addWidget(self.detail_row)
        # output_row
        self.output_row = OutputFileRow(self.body_section)
        self.output_row.setObjectName("batchOutputRow")
        self.output_row.location_requested.connect(
            lambda _path: self.action_requested.emit("open_output_location", self._entry.file_path)
        )
        self.output_row.details_requested.connect(
            lambda: self.action_requested.emit("show_output_details", self._entry.file_path)
        )
        body_layout.addWidget(self.output_row)

        root.addWidget(self.body_section)

        # ── Actions row ────────────────────────────────────────────
        self.actions_row = QWidget(self)
        self.actions_row.setObjectName("batchActionsRow")
        actions_layout = WrapRowLayout(self.actions_row)
        set_metric(actions_layout, "setContentsMargins", 0, _SPACING_XS, 0, 0)
        set_metric(actions_layout, "setSpacing", _SPACING_XS)
        self.primary_action_button = QPushButton(self.actions_row)
        self.reset_button = QPushButton(self.actions_row)
        self.remove_button = QPushButton(self.actions_row)
        set_action_icon(self.primary_action_button, "info.svg")
        set_action_icon(self.reset_button, "refresh.svg")
        set_action_icon(self.remove_button, "delete.svg")
        self.primary_action_button.clicked.connect(self._emit_primary_action)
        self.reset_button.clicked.connect(lambda: self.action_requested.emit("reset_failed", self._entry.file_path))
        self.remove_button.clicked.connect(lambda: self.action_requested.emit("remove_entry", self._entry.file_path))
        for btn in (self.primary_action_button, self.reset_button, self.remove_button):
            set_metric(btn, "setMinimumWidth", Sizing.BUTTON_MIN_WIDTH)
            set_metric(btn, "setMinimumHeight", Sizing.CONTROL_HEIGHT)
            actions_layout.addWidget(btn)
        root.addWidget(self.actions_row)
        root.addStretch(1)

    @staticmethod
    def _create_body_row(
        label_text: str,
        value_text: str,
        *,
        row_object_name: str = "batchInfoRow",
        value_object_name: str,
        elide_middle: bool = False,
    ) -> QWidget:
        row = QWidget()
        row.setObjectName(row_object_name)
        row_layout = QBoxLayout(QBoxLayout.Direction.LeftToRight, row)
        row_layout.setContentsMargins(0, 0, 0, 0)
        set_metric(row_layout, "setSpacing", _SPACING_XS)
        alignment = Qt.AlignmentFlag.AlignVCenter if elide_middle else Qt.AlignmentFlag.AlignTop
        row_layout.setAlignment(alignment)
        title = QLabel(label_text, row)
        title.setObjectName("batchInfoLabel")
        row_layout.addWidget(title, alignment=alignment)
        value = MiddleElidedLabel(value_text, row) if elide_middle else WrappingLabel(value_text, row)
        value.setObjectName(value_object_name)
        if not elide_middle:
            value.setTextFormat(Qt.TextFormat.PlainText)
            value.setWordWrap(True)
        row_layout.addWidget(value, stretch=1, alignment=alignment)
        return row

    def _apply_entry(self, entry: BatchFileEntry) -> None:
        """Apply BatchFileEntry data to this card's widgets."""
        self._entry = entry
        self._apply_leading_marker()

        # Name
        self.name_label.setText(_soft_wrap_filename(entry.file_name))
        self.name_label.set_file_path(entry.file_path)
        self.name_label.setEnabled(entry.source_location_available)
        source_description = entry.source_preview or entry.file_path
        self.name_label.setToolTip(safe_tooltip_text(source_description))
        self.name_label.setAccessibleName(entry.file_name)
        self.name_label.setAccessibleDescription(source_description)

        # Info badge
        self.info_badge.setText(
            f"{entry.detected_format.upper()} · {_format_size(entry.size_bytes)} · {status_text(entry)}"
        )

        format_notice = render_file_format_notice(entry)
        self.format_notice_badge.setText(format_notice)
        self.format_notice_badge.setToolTip(safe_tooltip_text(entry.warning_message or ""))
        self.format_notice_badge.setAccessibleName(format_notice)
        self.format_notice_badge.setAccessibleDescription(entry.warning_message or format_notice)
        self.format_notice_badge.setVisible(bool(format_notice))
        self.badge_strip.setVisible(bool(format_notice))

        # Body rows
        source_path_text = _source_path_text(entry.file_path) if entry.source_location_available else ""
        self._set_row_text(self.path_row, "", source_path_text)
        self.open_location_button.setVisible(entry.source_location_available and bool(source_path_text))
        detail_text = self._get_detail_text(entry)
        detail_label = self._get_detail_label_text(entry)
        self._set_row_text(self.detail_row, detail_label, detail_text)
        self._apply_detail_tone(entry)
        self.output_row.set_output(entry.output_path or "", len(entry.output_paths) or bool(entry.output_path))

        # Action buttons
        self._apply_action_buttons(entry)

    def set_sequence_number(self, number: int) -> None:
        """Show the current list position while the entry has no status icon."""
        self._sequence_number = max(1, int(number))
        self._apply_leading_marker()

    def _apply_leading_marker(self) -> None:
        """Render the old list's sequence-or-terminal-status marker."""
        entry = self._entry
        icon = _load_status_icon(entry.status)
        if icon.isNull():
            sequence_text = str(self._sequence_number) if self._sequence_number is not None else ""
            self.status_button.setIcon(QIcon())
            self.status_button.setText(sequence_text)
            self.status_button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
            self.status_button.setAccessibleName(sequence_text)
            self.status_button.setToolTip(sequence_text)
        else:
            self.status_button.setText("")
            self.status_button.setIcon(icon)
            self.status_button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            label = status_label(entry)
            self.status_button.setAccessibleName(label)
            self.status_button.setToolTip(label)
        action = self._status_action()
        if action:
            hint = _t("file_locations.output") if action == "open_output_location" else _t("activity.details")
            self.status_button.setToolTip(f"{self.status_button.accessibleName()} · {hint}")
        self.status_button.setAccessibleDescription(self.status_button.toolTip())
        self.status_button.setFocusPolicy(Qt.FocusPolicy.StrongFocus if action else Qt.FocusPolicy.NoFocus)
        self.status_button.setCursor(Qt.CursorShape.PointingHandCursor if action else Qt.CursorShape.ArrowCursor)

    def _status_action(self) -> str:
        if self._entry.status == "completed" and self._entry.output_path:
            return "open_output_location"
        return {"failed": "show_error_details", "skipped": "show_skip_details", "cancelled": "show_output_details"}.get(
            self._entry.status, ""
        )

    def _activate_status(self) -> None:
        action = self._status_action()
        if action:
            self.action_requested.emit(action, self._entry.file_path)

    @staticmethod
    def _set_row_text(row: QWidget, label: str, value: str) -> None:
        """Set label and value text on a body row."""
        layout = row.layout()
        if layout is None or layout.count() < 2:
            return
        title = layout.itemAt(0)
        val = layout.itemAt(1)
        title_widget = title.widget() if title is not None else None
        if title_widget is not None:
            title_widget.setText(label)  # pyright: ignore[reportOptionalMemberAccess, reportAttributeAccessIssue]
            title_widget.setVisible(bool(label.strip()))
        if val is not None and val.widget() is not None:
            value_widget = val.widget()
            if isinstance(value_widget, MiddleElidedLabel):
                value_widget.set_full_text(value)
            else:
                value_widget.setText(value)  # pyright: ignore[reportOptionalMemberAccess, reportAttributeAccessIssue]

    def _get_detail_text(self, entry: BatchFileEntry) -> str:
        """Get detail text for the detail row."""
        if entry.error_message:
            return entry.error_message
        if entry.skip_reason:
            return entry.skip_reason
        if entry.warning_message:
            return render_remaining_file_warnings(entry) if render_file_format_notice(entry) else entry.warning_message
        if entry.source_preview:
            return entry.source_preview
        return ""

    def _get_detail_label_text(self, entry: BatchFileEntry) -> str:
        """Get the label for the detail row."""
        if entry.status == "cancelled":
            return _t("components.file_drop.status.cancelled", "Cancelled")
        if entry.error_message:
            return _t("common.error", "Error")
        if entry.skip_reason:
            return _t("components.file_drop.status.skipped", "Skipped")
        if entry.warning_message and render_file_format_notice(entry) and not render_remaining_file_warnings(entry):
            return ""
        if entry.source_preview:
            return _t("components.file_drop.clipboard_preview_label", "Preview")
        return _t("editors.common.description", "Description")

    def _apply_detail_tone(self, entry: BatchFileEntry) -> None:
        """Bind the visible detail row to the existing semantic QSS contract."""
        title = self._get_row_label_widget(self.detail_row)
        value = self._get_row_value_widget(self.detail_row)
        tone = "secondary"
        title_tone = "secondary"
        if entry.error_message:
            tone = title_tone = "danger"
        elif entry.skip_reason:
            tone = title_tone = "warning"
        elif entry.warning_message:
            tone = "warning"
        apply_theme_class(title, title_tone)
        if value is not None:
            value.setProperty("detailRole", tone)
            apply_theme_class(value, tone)

    def _apply_action_buttons(self, entry: BatchFileEntry) -> None:
        """Configure action buttons based on entry status."""
        status = entry.status

        # Primary action
        if status == "skipped" and entry.skip_reason:
            self._set_button(
                self.primary_action_button,
                _t("components.file_drop.batch_list.action_view_skip"),
                True,
            )
            self._primary_action_key = "show_skip_details"
        elif status == "failed" and entry.error_message:
            self._set_button(
                self.primary_action_button,
                _t("components.file_drop.batch_list.action_view_error"),
                True,
            )
            self._primary_action_key = "show_error_details"
        else:
            self.primary_action_button.hide()
            self._primary_action_key = None

        # Only the list state is reset. The task guide owns actual retries.
        if status == "failed":
            self._set_button(
                self.reset_button,
                _t("components.file_drop.batch_list.reset_to_pending"),
                True,
            )
            self._secondary_action_visibility["reset"] = True
        else:
            self.reset_button.hide()
            self._secondary_action_visibility["reset"] = False

        self.remove_button.setText(_t("components.file_drop.batch_list.action_remove"))
        self._secondary_action_visibility["remove"] = True

    @staticmethod
    def _set_button(button: QPushButton, text: str, enabled: bool) -> None:
        button.setText(text)
        button.setEnabled(enabled)
        if enabled:
            button.show()
        else:
            button.hide()

    def _emit_primary_action(self) -> None:
        if self._primary_action_key:
            self.action_requested.emit(self._primary_action_key, self._entry.file_path)

    # ── Pulse animation ────────────────────────────────────────────────

    def pulse_processing_transition(self) -> None:
        """Play the 220ms processing pulse animation on the info badge."""
        if self._status_badge_pulse is not None:
            self._status_badge_pulse.stop()
            self._status_badge_pulse.deleteLater()
        self._status_badge_pulse_base_size = self.info_badge.font().pointSizeF()
        animation = QVariantAnimation(self)
        animation.setDuration(220)
        animation.setStartValue(0)
        animation.setKeyValueAt(0.5, 2)
        animation.setEndValue(0)
        animation.valueChanged.connect(lambda value: self._apply_pulse(int(value)))
        animation.finished.connect(self._finish_pulse)
        self._status_badge_pulse = animation
        animation.start()

    def _apply_pulse(self, delta: int) -> None:
        font = self.info_badge.font()
        base_size = self._status_badge_pulse_base_size
        if base_size is None:
            base_size = font.pointSizeF()
        if base_size <= 0:
            return
        font.setPointSizeF(max(1, base_size + int(delta)))
        self.info_badge.setFont(font)

    def _finish_pulse(self) -> None:
        self._apply_pulse(0)
        self._status_badge_pulse_base_size = None

    # ── Visibility / interaction state ─────────────────────────────────

    def set_interaction_state(self, *, selected: bool, current: bool) -> None:
        self._is_selected = selected
        self._is_current = current
        self._refresh_card_state()

    def enterEvent(self, event) -> None:
        self._is_hovered = True
        self._refresh_card_state()
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:
        self._is_hovered = False
        self._refresh_card_state()
        super().leaveEvent(event)

    def _refresh_card_state(self) -> None:
        self.setProperty("stateHovered", self._is_hovered)
        self.setProperty("stateSelected", self._is_selected)
        self.setProperty("stateCurrent", self._is_current)
        self._apply_visibility_for_state()
        self._sync_item_size_hint()
        self.style().unpolish(self)
        self.style().polish(self)
        self.update()

    def _apply_visibility_for_state(self) -> None:
        """Apply visibility rules matching old behavior.

        - badge_strip: always visible
        - info_badge: always visible
        - path_row: always visible when a source directory is available
        - detail_row: visible when (selected OR current OR hovered) AND has content
        - output_row: visible for completed or retained failed outputs
        - reset_button: visible when hovered/selected/current and applicable
        - remove_button: visible when hovered/selected/current and applicable
        - actions_row: visible when any action button is visible
        - body_section: visible while the source path or detail row is visible
        """
        expanded = self._is_selected or self._is_current or self._is_hovered
        self.badge_strip.setVisible(not self.format_notice_badge.isHidden())
        self.info_badge.setVisible(True)
        path_label = self._get_row_value_widget(self.path_row)
        if isinstance(path_label, MiddleElidedLabel):
            has_path = bool(path_label.full_text.strip())
        else:
            has_path = bool(path_label.text().strip()) if path_label else False
        self.path_row.setVisible(has_path)
        # detail_row visible when expanded and has content
        detail_label = self._get_row_value_widget(self.detail_row)
        has_detail = bool(detail_label.text().strip()) if detail_label else False
        self.detail_row.setVisible(expanded and has_detail)
        if isinstance(detail_label, WrappingLabel) and expanded and has_detail:
            detail_label.sync_wrapped_height()
        self.output_row.setVisible(bool(self._entry.output_path) and self._entry.status in {"completed", "failed"})
        self.reset_button.setVisible(expanded and self._secondary_action_visibility.get("reset", False))
        self.remove_button.setVisible(expanded and self._secondary_action_visibility.get("remove", False))
        any_visible = any(
            not btn.isHidden() for btn in (self.primary_action_button, self.reset_button, self.remove_button)
        )
        self.actions_row.setVisible(any_visible)
        self.body_section.setVisible(has_path or not self.detail_row.isHidden() or not self.output_row.isHidden())

    @staticmethod
    def _get_row_label_widget(row: QWidget) -> QLabel | None:
        layout = row.layout()
        if layout is None or layout.count() < 1:
            return None
        item = layout.itemAt(0)
        if item is not None and isinstance(item.widget(), QLabel):
            return _cast(QLabel, item.widget())
        return None

    @staticmethod
    def _get_row_value_widget(row: QWidget) -> QLabel | None:
        layout = row.layout()
        if layout is None or layout.count() < 2:
            return None
        item = layout.itemAt(1)
        if item is not None and isinstance(item.widget(), QLabel):
            return _cast(QLabel, item.widget())
        return None

    # ── List item binding ──────────────────────────────────────────────

    def _sync_item_size_hint(self) -> None:
        layout = self.layout()
        if layout is not None and self.width() > 0:
            height = max(layout.minimumSize().height(), layout.totalHeightForWidth(self.width()))
            if self.minimumHeight() != height:
                self.setMinimumHeight(height)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._apply_compact_mode()
        self._sync_item_size_hint()

    def event(self, event) -> bool:
        handled = super().event(event)
        timer = getattr(self, "_typography_layout_timer", None)
        if event.type() == QEvent.Type.LayoutRequest and timer is not None:
            timer.start(0)
        return handled

    def changeEvent(self, event) -> None:
        super().changeEvent(event)
        if event.type() == QEvent.Type.PaletteChange and hasattr(self, "status_button"):
            self._apply_leading_marker()
        if event.type() in {QEvent.Type.FontChange, QEvent.Type.StyleChange} and hasattr(self, "name_label"):
            self._typography_layout_timer.start(0)

    def _sync_typography_layout(self) -> None:
        self._apply_compact_mode()
        self._sync_item_size_hint()

    def _apply_compact_mode(self) -> None:
        _clayout = _cast(QLayout, self.layout())
        content_width = max(
            0,
            self.width() - _clayout.contentsMargins().left() - _clayout.contentsMargins().right(),
        )
        # The decision must not depend on live child geometry or visibility:
        # TopToBottom stretches the marker to the full row width, which used to
        # feed back into this calculation and make compact mode irreversible.
        # Scale the fixed design threshold only with the global typography
        # preset so every status in a category makes the same decision.
        from docwen_gui.styles.theme_manager import ThemeManager

        font_size = resolve_font_size_preset(ThemeManager.get_instance().get_font_size_preset())
        compact_threshold = dp(self._COMPACT_WIDTH_THRESHOLD * font_size / DEFAULT_FONT_SIZE)
        compact = 0 < content_width < compact_threshold
        if compact == self._is_compact:
            return
        self._is_compact = compact
        self._header_layout.removeWidget(self.name_label)
        self._header_layout.removeWidget(self.info_badge)
        self._header_layout.addWidget(self.name_label, 0, 1, 1, 2 if compact else 1)
        self._header_layout.addWidget(
            self.info_badge,
            1 if compact else 0,
            1 if compact else 2,
            1,
            2 if compact else 1,
            Qt.AlignmentFlag.AlignTop,
        )
        spacing = dp(_SPACING_SM) if compact else dp(_SPACING_XS)
        self._header_layout.setSpacing(spacing)
        if compact:
            self.name_label.setWordWrap(True)
        self.updateGeometry()


# ── BatchList main widget ──────────────────────────────────────────────


class BatchList(QWidget):
    """Main batch file list widget with 6 category tabs.

    This is the user-visible component. All state lives in the ViewModel.
    The widget only renders state and delegates user actions to the ViewModel.

    Signals:
        entry_action_requested: emitted when a user clicks on an entry action.
    """

    entry_action_requested = Signal(str, str)  # action_key, file_path
    selection_changed = Signal(object)  # current file_path or None

    def __init__(
        self,
        view_model: BatchListViewModel,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._vm = view_model
        self._tabs: dict[str, BatchListView] = {}
        self._details: BatchEntryItemWidget | None = None
        self._shown_file: str | None = None
        self._pivot_items: dict[str, QWidget] = {}
        self._pivot_compact_mode = False
        self._category_reflow_timer = QTimer(self)
        self._category_reflow_timer.setSingleShot(True)
        self._category_reflow_timer.timeout.connect(self._refresh_pivot_labels)
        self._suspend_selection_sync = False

        self.setObjectName("batchListSurface")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)

        self._build_ui()
        self._wire_view_model()
        self._sync_existing_entries()

    @property
    def view_model(self) -> BatchListViewModel:
        return self._vm

    # ── UI construction ────────────────────────────────────────────────

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        set_metric(layout, "setContentsMargins", _SPACING_XS, _SPACING_XS, _SPACING_XS, _SPACING_XS)
        set_metric(layout, "setSpacing", _SPACING_SM)

        # ── Summary section ─────────────────────────────────────────
        self._build_summary_section()

        # ── Tab section ─────────────────────────────────────────────
        self.tabs_frame = QFrame(self)
        self.tabs_frame.setObjectName("batchListTabsFrame")
        tabs_layout = QVBoxLayout(self.tabs_frame)
        set_metric(tabs_layout, "setContentsMargins", _SPACING_XS, _SPACING_XS, _SPACING_XS, _SPACING_XS)
        set_metric(tabs_layout, "setSpacing", _SPACING_XS)

        try:
            from qfluentwidgets import Pivot as FluentPivot
        except ImportError:
            FluentPivot = None  # fallback: use a plain widget

        if FluentPivot is not None:
            self.category_pivot = FluentPivot(self.tabs_frame)
            self.category_pivot.installEventFilter(self)
        else:
            # Fallback: use a horizontal layout with buttons
            pivot_container = QWidget(self.tabs_frame)
            QHBoxLayout(pivot_container)
            self.category_pivot = pivot_container
        self.category_pivot.setObjectName("batchCategoryPivot")
        self.category_pivot.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.category_pivot.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        pivot_layout = self.category_pivot.layout()
        if pivot_layout is not None:
            pivot_layout.setSizeConstraint(QLayout.SizeConstraint.SetNoConstraint)

        self.category_stack = QStackedWidget(self.tabs_frame)
        self.category_stack.setObjectName("batchCategoryStack")

        tabs_layout.addWidget(self.category_pivot, 0)
        self._category_selector = ScrollSafeComboBox(self.tabs_frame)
        self._category_selector.setObjectName("batchCategorySelector")
        for category in _CATEGORY_ORDER:
            self._category_selector.addItem(self._category_tab_label(category, 0), category)
        self._category_selector.currentIndexChanged.connect(
            lambda _index: self._activate_tab(str(self._category_selector.currentData()))
        )
        self._category_selector.hide()
        tabs_layout.addWidget(self._category_selector)
        self.tabs_frame.installEventFilter(self)
        tabs_layout.addWidget(self.category_stack, 3)
        self.inspector = QScrollArea(self.tabs_frame)
        self.inspector.setObjectName("batchInspector")
        self.inspector.setFrameShape(QFrame.Shape.NoFrame)
        self.inspector.setWidgetResizable(True)
        self.inspector.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.inspector.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.inspector.hide()
        tabs_layout.addWidget(self.inspector, 2)

        layout.addWidget(self.tabs_frame, 1)

        # Build 6 category tabs
        for category in _CATEGORY_ORDER:
            list_widget = BatchListView(category, self.category_stack)
            list_widget.setAccessibleName(self._category_tab_label(category, 0))
            list_widget.selectionModel().currentChanged.connect(self._handle_selection_changed)
            list_widget.move_requested.connect(self._move_current_item)
            list_widget.remove_requested.connect(self.remove_selection)
            list_widget.activated.connect(self._activate_entry)
            list_widget.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            list_widget.customContextMenuRequested.connect(
                lambda pos, cat=category: self._show_item_context_menu(cat, pos)
            )
            list_widget.menu_requested.connect(lambda cat=category: self._show_keyboard_menu(cat))
            self._tabs[category] = list_widget
            self.category_stack.addWidget(list_widget)

            if isinstance(self.category_pivot, FluentPivot) if FluentPivot else False:
                label = self._category_tab_label(category, 0)
                self.category_pivot.addItem(  # pyright: ignore[reportAttributeAccessIssue]
                    category,
                    label,
                    onClick=lambda _checked=False, c=category: self._activate_tab(c),
                )
                pivot_item = getattr(self.category_pivot, "items", {}).get(category)
                if pivot_item is not None:
                    self._pivot_items[category] = pivot_item

        tabs_layout.insertWidget(0, self.summary_section)

        # Activate the ViewModel's current tab when the widget is created from
        # pre-populated state, such as app startup with initial files.
        initial_category = self._vm.current_category
        if initial_category not in self._tabs:
            initial_category = _CATEGORY_ORDER[0]
        self._activate_tab(initial_category)
        self._apply_focus_navigation()

    def _build_summary_section(self) -> None:
        """Build summary bar with filter, summary, reorder, sort buttons."""
        self.summary_section = QFrame(self)
        self.summary_section.setObjectName("batchListSummarySection")
        summary_layout = QVBoxLayout(self.summary_section)
        summary_layout.setContentsMargins(0, 0, 0, 0)
        set_metric(summary_layout, "setSpacing", _SPACING_XS)

        summary_header = QFrame(self.summary_section)
        summary_header.setObjectName("batchListSummaryHeader")
        self._summary_header = summary_header
        self._summary_header_compact = False
        header_row = QGridLayout(summary_header)
        self._summary_header_layout = header_row
        header_row.setContentsMargins(0, 0, 0, 0)
        set_metric(header_row, "setSpacing", _SPACING_XS)

        self.filter_button = QPushButton(_t("components.file_drop.batch_list.filter_button", "Filter: All"))
        self.filter_button.setObjectName("batchFilterButton")
        set_metric(self.filter_button, "setMinimumHeight", Sizing.CONTROL_HEIGHT)
        self.filter_button.clicked.connect(self._show_filter_menu)
        header_row.addWidget(self.filter_button, 0, 0, alignment=Qt.AlignmentFlag.AlignLeft)
        header_row.setColumnStretch(0, 1)

        reorder_frame = QFrame(summary_header)
        reorder_row = QHBoxLayout(reorder_frame)
        reorder_row.setContentsMargins(0, 0, 0, 0)
        set_metric(reorder_row, "setSpacing", _SPACING_XS)

        self.move_up_button = QPushButton(_t("components.file_drop.batch_list.action_move_up", "Move Up"))
        self.move_down_button = QPushButton(_t("components.file_drop.batch_list.action_move_down", "Move Down"))
        set_action_icon(self.move_up_button, "move_up.svg")
        set_action_icon(self.move_down_button, "move_down.svg")
        self.move_up_button.setObjectName("batchReorderButton")
        self.move_down_button.setObjectName("batchReorderButton")
        set_metric(self.move_up_button, "setMinimumHeight", Sizing.CONTROL_HEIGHT)
        set_metric(self.move_down_button, "setMinimumHeight", Sizing.CONTROL_HEIGHT)
        move_up_hint = f"{self.move_up_button.text()} (Ctrl+↑)"
        move_down_hint = f"{self.move_down_button.text()} (Ctrl+↓)"
        self.move_up_button.setToolTip(move_up_hint)
        self.move_down_button.setToolTip(move_down_hint)
        self.move_up_button.setAccessibleName(self.move_up_button.text())
        self.move_down_button.setAccessibleName(self.move_down_button.text())
        self.move_up_button.setAccessibleDescription(move_up_hint)
        self.move_down_button.setAccessibleDescription(move_down_hint)
        self.move_up_button.clicked.connect(self._move_current_item_up)
        self.move_down_button.clicked.connect(self._move_current_item_down)
        reorder_row.addWidget(self.move_up_button)
        reorder_row.addWidget(self.move_down_button)

        self.sort_button = QPushButton(_t("components.file_drop.batch_list.sort_button", "Sort: Custom"))
        self.sort_button.setObjectName("batchSortButton")
        set_metric(self.sort_button, "setMinimumHeight", Sizing.CONTROL_HEIGHT)
        self.sort_button.clicked.connect(self._show_sort_menu)
        reorder_row.addWidget(self.sort_button)

        self._summary_reorder_frame = reorder_frame
        header_row.addWidget(reorder_frame, 0, 1, alignment=Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignTop)
        summary_header.installEventFilter(self)
        summary_layout.addWidget(summary_header)

        self.summary_label = QLabel(_t("components.file_drop.batch_list.no_batch_files", "No batch files"))
        self.summary_label.setObjectName("batchListSummaryLabel")
        self.summary_label.setWordWrap(True)
        summary_layout.addWidget(self.summary_label)

    # ── ViewModel wiring ───────────────────────────────────────────────

    def _wire_view_model(self) -> None:
        vm = self._vm
        vm.files_added.connect(self._on_files_added)
        vm.files_removed.connect(self._on_files_removed)
        vm.files_cleared.connect(self._on_files_cleared)
        vm.status_changed.connect(self._on_status_changed)
        vm.input_reservations_changed.connect(self._refresh_remove_button)
        vm.filter_changed.connect(self._on_filter_changed)
        vm.sort_changed.connect(self._on_sort_changed)
        vm.category_order_changed.connect(self._apply_sort_for_category)
        vm.current_category_changed.connect(self._on_category_changed)
        vm.reorder_requested.connect(self._apply_sort_for_category)
        vm.pulse_requested.connect(self._on_pulse_requested)

    def _sync_existing_entries(self) -> None:
        self._rebuild()
        self._refresh_filter_button()
        self._refresh_sort_button()

    def _rebuild(self, category: str | None = None) -> None:
        self._suspend_selection_sync = True
        try:
            for key in [category] if category else _CATEGORY_ORDER:
                self._tabs[key].project(*self._vm.project_category(key))
        finally:
            self._suspend_selection_sync = False
        self._refresh_titles()
        self._handle_selection_changed()

    def _on_files_added(self, added: list[str], failed: list[tuple[str, str]]) -> None:
        if added:
            self._rebuild()
        if failed:
            from .batch_dialogs import show_batch_add_failed_dialog

            show_batch_add_failed_dialog(self, failed)

    def _on_files_removed(self, _paths: list[str]) -> None:
        self._rebuild()
        categories = self._present_categories()
        if categories and self._vm.current_category not in categories:
            self._activate_tab(categories[0])

    def _on_files_cleared(self) -> None:
        self._refresh_sort_button()
        self._rebuild()

    def _on_status_changed(self, paths: tuple[str, ...]) -> None:
        # All rows have their final state. A filtered category needs at most one sort.
        rebuilt: set[str] = set()
        current = self.get_current_file()
        for path in paths:
            category = self._vm.get_file_display_category(path)
            if not category or category in rebuilt:
                continue
            entry = self._vm.get_file_entry(path)
            if entry is None:
                continue
            model = self._tabs[category].projection
            if self._vm.entry_matches_filter(entry) != (path in model.rows):
                self._rebuild(category)
                rebuilt.add(category)
            else:
                model.refresh(path)
        if not rebuilt and current in paths:
            self._refresh_details()

    def _on_filter_changed(self, _filter_key: str) -> None:
        self._rebuild()
        self._refresh_filter_button()

    def _on_sort_changed(self, _sort_key: str, _ascending: bool) -> None:
        self._rebuild()
        self._refresh_sort_button()

    def _on_category_changed(self, category: str) -> None:
        if category in self._tabs:
            self._apply_active_tab(category)
            self._handle_selection_changed()

    def _on_pulse_requested(self, file_path: str) -> None:
        if self._details and self._details._entry.file_path == file_path:
            self._details.pulse_processing_transition()

    # ── Tab navigation ─────────────────────────────────────────────────

    def _activate_tab(self, category: str) -> None:
        if category not in self._tabs:
            return
        if not self._vm.activate_tab(category):
            self._apply_active_tab(category)

    def _apply_active_tab(self, category: str) -> None:
        """Render the active VM tab without mutating ViewModel state."""
        list_widget = self._tabs[category]
        self.category_stack.setCurrentWidget(list_widget)
        with QSignalBlocker(self._category_selector):
            self._category_selector.setCurrentIndex(self._category_selector.findData(category))
        with contextlib.suppress(Exception):
            if hasattr(self.category_pivot, "setCurrentItem"):
                self.category_pivot.setCurrentItem(category)  # pyright: ignore[reportAttributeAccessIssue]
        self._refresh_pivot_labels()
        self._refresh_pivot_states()

    def _category_tab_label(self, category: str, count: int, *, include_count: bool = True) -> str:
        """Build the tab label: 'Category · N'."""
        label = _t(f"file_types.{category}", category)
        if include_count and count > 0:
            label = f"{label} · {count}"
        return label

    # ── Event handling ─────────────────────────────────────────────────

    def focusInEvent(self, event) -> None:
        super().focusInEvent(event)
        self._focus_current_list()

    def _focus_current_list(self) -> None:
        category = self._vm.current_category
        if category not in self._tabs:
            return
        list_widget = self._tabs[category]
        if list_widget.projection.rowCount() > 0:
            list_widget.setFocus(Qt.FocusReason.OtherFocusReason)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._sync_summary_header_layout()
        self._refresh_pivot_labels()

    def eventFilter(self, watched, event) -> bool:
        if watched in (self.tabs_frame, self.category_pivot) and event.type() in {
            QEvent.Type.Resize,
            QEvent.Type.LayoutRequest,
            QEvent.Type.FontChange,
            QEvent.Type.StyleChange,
        }:
            self._category_reflow_timer.start(0)
        if watched is self._summary_header and event.type() == QEvent.Type.LayoutRequest:
            self._sync_summary_header_layout()
        if (
            watched is self.category_pivot
            and event.type() == QEvent.Type.KeyPress
            and self._handle_pivot_key_press(event)
        ):
            return True
        return super().eventFilter(watched, event)

    def _sync_summary_header_layout(self) -> None:
        """Wrap summary controls instead of squeezing their labels at large type sizes."""
        available_width = self._summary_header.contentsRect().width()
        if available_width <= 0:
            return
        required_width = (
            self.filter_button.sizeHint().width()
            + self._summary_reorder_frame.sizeHint().width()
            + self._summary_header_layout.horizontalSpacing()
        )
        compact = required_width + (dp(_SPACING_SM) * 2) > available_width
        if compact == self._summary_header_compact:
            return
        self._summary_header_compact = compact
        self._summary_header_layout.removeWidget(self._summary_reorder_frame)
        row = 1 if compact else 0
        column = 0 if compact else 1
        alignment = Qt.AlignmentFlag.AlignLeft if compact else Qt.AlignmentFlag.AlignRight
        self._summary_header_layout.addWidget(
            self._summary_reorder_frame,
            row,
            column,
            alignment=alignment | Qt.AlignmentFlag.AlignTop,
        )
        self._summary_header.updateGeometry()

    def _handle_pivot_key_press(self, event: QKeyEvent) -> bool:
        if event.modifiers() != Qt.KeyboardModifier.NoModifier:
            return False
        if event.key() not in {Qt.Key.Key_Left, Qt.Key.Key_Right}:
            return False
        current = self._vm.current_category
        categories = self._present_categories()
        if not categories:
            return False
        try:
            idx = categories.index(current)
        except ValueError:
            idx = 0
        offset = -1 if event.key() == Qt.Key.Key_Left else 1
        if self.layoutDirection() == Qt.LayoutDirection.RightToLeft:
            offset = -offset
        next_idx = max(0, min(len(categories) - 1, idx + offset))
        if next_idx == idx:
            return False
        self._activate_tab(categories[next_idx])
        return True

    def _apply_focus_navigation(self) -> None:
        """Set up Tab order: category_pivot -> list -> up -> down -> sort -> pivot."""
        for list_widget in self._tabs.values():
            self.setTabOrder(self.category_pivot, list_widget)
        self.setTabOrder(self._tabs[_CATEGORY_ORDER[-1]], self.move_up_button)
        self.setTabOrder(self.move_up_button, self.move_down_button)
        self.setTabOrder(self.move_down_button, self.sort_button)
        self.setTabOrder(self.sort_button, self.category_pivot)

    # ── Selection management ───────────────────────────────────────────

    def _handle_selection_changed(self) -> None:
        if self._suspend_selection_sync:
            return
        self._update_reorder_buttons()
        current = self.get_current_file()
        self._refresh_details()
        if self._shown_file != current:
            self._shown_file = current
            self.selection_changed.emit(current)

    def _refresh_details(self) -> None:
        view = self._tabs[self._vm.current_category]
        row = view.currentIndex().row()
        if row < 0:
            self.inspector.hide()
            if self._details:
                self._details.action_requested.disconnect(self._handle_entry_action)
                self._details.hide()
                self.inspector.takeWidget()
                self._details.deleteLater()
                self._details = None
            return
        entry = view.projection.entries[row]
        if self._details is None:
            self._details = BatchEntryItemWidget(entry)
            self._details.action_requested.connect(self._handle_entry_action)
            self.inspector.setWidget(self._details)
            self.inspector.show()
        else:
            if self._details._entry is not entry:
                self.inspector.verticalScrollBar().setValue(0)
                if self._details._status_badge_pulse is not None:
                    self._details._status_badge_pulse.stop()
                    self._details._finish_pulse()
            self._details._apply_entry(entry)
        self._refresh_remove_button()
        self._details.set_sequence_number(row + 1)
        self._details.set_interaction_state(selected=True, current=True)

    def _refresh_remove_button(self) -> None:
        # A terminal row can still be owned until its worker has drained.
        if self._details is not None:
            self._details.remove_button.setEnabled(self._vm.can_remove_file(self._details._entry.file_path))

    def _activate_entry(self, index: QModelIndex) -> None:
        if index != self._tabs[self._vm.current_category].currentIndex() or not self._details:
            return
        if self._details._status_action():
            self._details._activate_status()
        elif self._details._entry.source_location_available:
            self.entry_action_requested.emit("open_source_location", self._details._entry.file_path)

    def get_current_file(self) -> str | None:
        return self._tabs[self._vm.current_category].current_path()

    def get_selected_files(self, category: str | None = None) -> list[str]:
        view = self._tabs.get(category or self._vm.current_category)
        if view is None:
            return []
        current = view.current_path()
        return view.selected_paths() or ([current] if current else [])

    def _handle_entry_action(self, action_key: str, file_path: str) -> None:
        """Handle an action from an entry widget."""
        if action_key == "reset_failed":
            self._vm.reset_failed_files([file_path])
            return
        if action_key == "remove_entry":
            if self._vm.remove_file(file_path):
                self._focus_current_list()
            return
        # Forward to external handlers
        self.entry_action_requested.emit(action_key, file_path)

    # ── Refresh UI ─────────────────────────────────────────────────────

    def _refresh_titles(self) -> None:
        self._refresh_pivot_labels()
        self._refresh_pivot_states()
        self._refresh_summary()

    def _present_categories(self) -> list[str]:
        # Filters change visibility, never the admitted categories or execution scope.
        return [category for category in _CATEGORY_ORDER if self._tabs[category].projection.total > 0]

    def _refresh_pivot_labels(self) -> None:
        categories = self._present_categories()
        self._category_selector.blockSignals(True)
        self._category_selector.clear()
        for category in categories:
            self._category_selector.addItem(
                self._category_tab_label(category, self._tabs[category].projection.rowCount()), category
            )
        self._category_selector.setCurrentIndex(self._category_selector.findData(self._vm.current_category))
        self._category_selector.blockSignals(False)
        for category, item in self._pivot_items.items():
            item.setVisible(category in categories)
        if not self._pivot_items:
            self.category_pivot.hide()
            self._category_selector.setVisible(len(categories) > 1)
            return
        layout = self.tabs_frame.layout()
        margins = layout.contentsMargins() if layout is not None else self.tabs_frame.contentsMargins()
        available = self.tabs_frame.contentsRect().width() - margins.left() - margins.right()
        self._pivot_compact_mode = self._pivot_required_width(include_count=True) > available
        self._set_pivot_labels(include_count=not self._pivot_compact_mode)
        use_selector = self._pivot_required_width(include_count=not self._pivot_compact_mode) > available
        self.category_pivot.setVisible(len(categories) > 1 and not use_selector)
        self._category_selector.setVisible(len(categories) > 1 and use_selector)

    def _pivot_required_width(self, *, include_count: bool) -> int:
        layout = self.category_pivot.layout()
        widths = 0
        for category, item in self._pivot_items.items():
            if category not in self._present_categories():
                continue
            label = self._category_tab_label(
                category, self._tabs[category].projection.rowCount(), include_count=include_count
            )
            metrics = item.fontMetrics()
            text_delta = metrics.horizontalAdvance(label) - metrics.horizontalAdvance(str(item.property("text") or ""))
            widths += max(item.minimumWidth(), item.sizeHint().width() + text_delta)
        if layout is not None:
            margins = layout.contentsMargins()
            widths += margins.left() + margins.right()
            widths += max(0, len(self._present_categories()) - 1) * max(0, layout.spacing())
        return widths

    def _set_pivot_labels(self, *, include_count: bool) -> None:
        for category, item in self._pivot_items.items():
            count = self._tabs[category].projection.rowCount()
            label = self._category_tab_label(
                category,
                count,
                include_count=include_count,
            )
            if hasattr(item, "setText"):
                item.setText(label)  # pyright: ignore[reportAttributeAccessIssue]

    def _refresh_pivot_states(self) -> None:
        if not self._pivot_items:
            return
        current = self._vm.current_category
        for category, item in self._pivot_items.items():
            count = self._tabs[category].projection.rowCount()
            is_current = category == current
            has_content = count > 0
            item.setProperty("isCurrentRoute", is_current)
            item.setProperty("hasContent", has_content)
            style = item.style()
            if style is not None:
                style.unpolish(item)
                style.polish(item)

    def _refresh_summary(self) -> None:
        total = self._vm.entry_count
        if total <= 0:
            text = _t("components.file_drop.batch_list.no_batch_files", "No batch files")
            self.summary_label.setText(text)
            self.summary_section.setProperty("hasFiles", False)
        else:
            text = _t(
                "components.file_drop.batch_list.total_files",
                f"{total} files loaded",
                total=total,
            )
            self.summary_label.setText(text)
            self.summary_section.setProperty("hasFiles", True)
        self.summary_section.style().unpolish(self.summary_section)
        self.summary_section.style().polish(self.summary_section)

    def _refresh_filter_button(self) -> None:
        filter_key = self._vm.active_filter
        from ..view_models.batch_list_vm import FILTER_OPTIONS

        label = "All"
        for fkey, fname, _statuses in FILTER_OPTIONS:
            if fkey == filter_key:
                label = _filter_option_label(fkey, fname)
                break
        text = _t(
            "components.file_drop.batch_list.filter_button_with_label",
            f"Filter: {label}",
            label=label,
        )
        self.filter_button.setText(text)

    def _refresh_sort_button(self) -> None:
        label = _sort_option_label(self._vm.sort_key)
        text = _t(
            "components.file_drop.batch_list.sort_button_with_label",
            f"Sort: {label}",
            label=label,
        )
        self.sort_button.setText(text)
        self.sort_button.setToolTip(text)

    def _update_reorder_buttons(self) -> None:
        category = self._vm.current_category
        if category not in self._tabs:
            self.move_up_button.setEnabled(False)
            self.move_down_button.setEnabled(False)
            return
        list_widget = self._tabs[category]
        row = list_widget.currentIndex().row()
        self.move_up_button.setEnabled(row > 0)
        self.move_down_button.setEnabled(0 <= row < list_widget.projection.rowCount() - 1)

    # ── Filter menu ────────────────────────────────────────────────────

    def _show_filter_menu(self) -> None:
        from ..view_models.batch_list_vm import FILTER_OPTIONS

        menu = QMenu(self)
        group = QActionGroup(menu)
        group.setExclusive(True)
        for fkey, fname, _statuses in FILTER_OPTIONS:
            action = menu.addAction(_filter_option_label(fkey, fname))
            action.setCheckable(True)
            action.setChecked(fkey == self._vm.active_filter)
            action.setData(fkey)
            group.addAction(action)
        chosen = menu.exec(self.filter_button.mapToGlobal(self.filter_button.rect().bottomLeft()))
        if chosen is not None:
            self._vm.set_status_filter(str(chosen.data()))

    # ── Sort menu ──────────────────────────────────────────────────────

    def _show_sort_menu(self) -> None:
        menu = QMenu(self)
        sort_group = QActionGroup(menu)
        sort_group.setExclusive(True)
        sort_options = [
            ("custom", _sort_option_label("custom")),
            ("name", _sort_option_label("name")),
            ("type", _sort_option_label("type")),
            ("size", _sort_option_label("size")),
            ("mtime", _sort_option_label("mtime")),
        ]
        for key, label in sort_options:
            action = menu.addAction(label)
            action.setCheckable(True)
            action.setChecked(key == self._vm.sort_key)
            action.setData(key)
            sort_group.addAction(action)

        menu.addSeparator()

        dir_group = QActionGroup(menu)
        dir_group.setExclusive(True)
        directional = self._vm.sort_key != "custom"
        dir_group.setEnabled(directional)
        asc_action = menu.addAction(_t("components.file_drop.batch_list.sort_ascending", "Ascending"))
        set_action_icon(asc_action, "move_up.svg")
        asc_action.setCheckable(True)
        asc_action.setChecked(directional and self._vm.sort_ascending)
        asc_action.setData(True)
        dir_group.addAction(asc_action)

        desc_action = menu.addAction(_t("components.file_drop.batch_list.sort_descending", "Descending"))
        set_action_icon(desc_action, "move_down.svg")
        desc_action.setCheckable(True)
        desc_action.setChecked(directional and not self._vm.sort_ascending)
        desc_action.setData(False)
        dir_group.addAction(desc_action)

        chosen = menu.exec(self.sort_button.mapToGlobal(self.sort_button.rect().bottomLeft()))
        if chosen is None:
            return
        if chosen in dir_group.actions():
            self._vm.set_sort_state(self._vm.sort_key, bool(chosen.data()))
        elif chosen in sort_group.actions():
            self._vm.set_sort_state(str(chosen.data()), self._vm.sort_ascending)

    # ── Sort application ───────────────────────────────────────────────

    def _apply_sort_for_category(self, category: str) -> None:
        self._rebuild(category)

    def _move_current_item_up(self) -> bool:
        return self._move_current_item(-1)

    def _move_current_item_down(self) -> bool:
        return self._move_current_item(1)

    def _move_current_item(self, offset: int) -> bool:
        category = self._vm.current_category
        view = self._tabs[category]
        row = view.currentIndex().row()
        visible = view.projection.entries
        target = row + offset
        if row < 0 or not 0 <= target < len(visible) or row == target:
            return False
        # Manual moves permute only visible slots. Filtered-out files must
        # keep their position in the actual conversion and merge order.
        ordered = self._vm.get_files_for_category(category)
        visible_paths = [entry.file_path for entry in visible]
        visible_paths.insert(target, visible_paths.pop(row))
        paths = iter(visible_paths)
        result = [next(paths) if path in view.projection.rows else path for path in ordered]
        self._vm.reorder_manual(category, result)
        self._focus_current_list()
        view.scrollTo(view.currentIndex())
        return True

    def _show_keyboard_menu(self, category: str) -> None:
        view = self._tabs[category]
        index = view.currentIndex()
        if index.isValid():
            view.scrollTo(index)
            self._show_item_context_menu(category, view.visualRect(index).center())

    def _show_item_context_menu(self, category: str, position: QPoint) -> None:
        list_widget = self._tabs[category]
        index = list_widget.indexAt(position)
        if not index.isValid():
            return
        file_path = index.data(Qt.ItemDataRole.UserRole)
        if not list_widget.selectionModel().isSelected(index):
            list_widget.setCurrentIndex(index)

        menu = QMenu(self)

        selected = self.get_selected_files(category)
        selected_failed, category_failed = self._vm.build_reset_targets(category, selected)
        if selected_failed:
            reset_selected = menu.addAction(_t("components.file_drop.batch_list.reset_selected_failed"))
            reset_selected.triggered.connect(lambda: self._vm.reset_failed_files(selected_failed))
            set_action_icon(reset_selected, "refresh.svg")

        if category_failed:
            reset_all = menu.addAction(_t("components.file_drop.batch_list.reset_all_failed"))
            reset_all.triggered.connect(lambda: self._vm.reset_failed_files(category_failed))
            set_action_icon(reset_all, "refresh.svg")

        # Error details for failed entries
        if file_path:
            entry = self._vm.get_file_entry(file_path)
            if entry is not None and entry.status == "failed" and entry.error_message:
                menu.addSeparator()
                _action_view = menu.addAction(
                    _t("components.file_drop.batch_list.action_view_error", "Show Error Details"),
                )
                _action_view.triggered.connect(
                    lambda: self.entry_action_requested.emit("show_error_details", file_path),
                )
                set_action_icon(_action_view, "error.svg")
                _action_copy = menu.addAction(
                    _t("diagnostics.preview"),
                )
                _action_copy.triggered.connect(
                    lambda: self.entry_action_requested.emit("show_diagnostics", file_path),
                )
                set_action_icon(_action_copy, "logging.svg")

        # Location and removal actions remain useful for one selected file too.
        if selected:
            menu.addSeparator()
            _action_remove = menu.addAction(
                _t(
                    "components.file_drop.batch_list.action_remove_selected",
                    "Remove Selected ({count})",
                    count=len(selected),
                ),
            )
            _action_remove.triggered.connect(lambda _checked=False, paths=selected: self._remove_selected(paths))
            _action_remove.setEnabled(all(self._vm.can_remove_file(path) for path in selected))
            set_action_icon(_action_remove, "delete.svg")
            locatable = [
                path
                for path in selected
                if (entry := self._vm.get_file_entry(path)) is not None and entry.source_location_available
            ]
            if locatable:
                _action_open = menu.addAction(
                    _t(
                        "components.file_drop.batch_list.action_open_selected_locations",
                        "Open Selected Locations ({count})",
                        count=len(locatable),
                    ),
                )
                _action_open.triggered.connect(
                    lambda _checked=False, paths=locatable: self._open_selected_locations(paths)
                )
                set_action_icon(_action_open, "open_folder.svg")

        menu.exec(list_widget.viewport().mapToGlobal(position))
        menu.deleteLater()

    def _remove_selected(self, paths: list[str]) -> None:
        if all(self._vm.can_remove_file(path) for path in paths):
            self._vm.remove_files(paths)

    def remove_selection(self) -> None:
        self._remove_selected(self._tabs[self._vm.current_category].selected_paths())

    def _open_selected_locations(self, paths: list[str]) -> None:
        for path in paths:
            entry = self._vm.get_file_entry(path)
            if entry is not None and entry.source_location_available:
                self.entry_action_requested.emit("open_source_location", path)

    # ── Public helpers ───────────────────────────────────────────────────

    def select_file(self, file_path: str) -> bool:
        """Select a visible file using the VM's canonical path spelling."""
        entry = self._vm.get_file_entry(file_path)
        category = self._vm.get_file_display_category(file_path)
        if not entry or not category:
            return False
        view = self._tabs[category]
        row = view.projection.rows.get(entry.file_path)
        if row is None:
            return False
        self._suspend_selection_sync = True
        try:
            self._activate_tab(category)
            index = view.projection.index(row)
            view.setCurrentIndex(index)
            view.scrollTo(index)
        finally:
            self._suspend_selection_sync = False
        self._handle_selection_changed()
        return True
