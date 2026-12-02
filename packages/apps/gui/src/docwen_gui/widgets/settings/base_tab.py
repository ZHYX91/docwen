"""Base classes for Settings tab widgets.

``BaseSettingsTab`` provides common helpers (add section, add card, create
checkbox / combobox / spinbox) shared by settings tabs.  All widgets bind to
``SettingsViewModel`` — they never touch config_manager or runtime directly.

``DynamicSettingsTab`` builds a form-driven tab from a schema dict.
"""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import QEvent, QPoint, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QCursor, QKeyEvent
from PySide6.QtWidgets import (
    QAbstractSpinBox,
    QApplication,
    QCheckBox,
    QComboBox,
    QDoubleSpinBox,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from docwen_gui.styles.ui_scale import dp, set_metric
from docwen_gui.widgets.value_controls import ScrollSafeComboBox, ScrollSafeDoubleSpinBox, ScrollSafeSpinBox

from ...resources import load_svg_icon
from ...styles.design_tokens import Sizing, Spacing
from ..action_button import ActionButton
from ..panel_card import ChoiceGroup, FormRow, PanelCard, WrappingLabel
from .check_box import SettingsCheckBox

SPACING_XS = Spacing.XS
SPACING_SM = Spacing.SM
SPACING_MD = Spacing.MD
SPACING_LG = Spacing.LG
SPACING_XL = Spacing.XL

CONTROL_HEIGHT = Sizing.CONTROL_HEIGHT

SETTINGS_TOGGLE_OBJECT_NAME = "settingsToggle"
SETTINGS_INFO_BUTTON_OBJECT_NAME = "settingsInfoButton"


class _SettingsFormLayout(QFormLayout):
    """Keep one page's field column and responsive breakpoint aligned."""

    def __init__(self, alignment_group: list[FormRow], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.alignment_group = alignment_group
        self.field_rows: list[FormRow] = []


def _apply_control_height(widget: QWidget) -> None:
    """Set a standard control height on a widget."""
    set_metric(widget, "setMinimumHeight", CONTROL_HEIGHT)


def _prepare_combo(widget: QComboBox) -> None:
    """Configure a QComboBox for settings use."""
    from PySide6.QtWidgets import QListView

    widget.setMaxVisibleItems(20)
    widget.setMinimumContentsLength(8)
    widget.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
    widget.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
    # Use a list view for the popup to get middle-elide on Windows
    view = QListView()
    view.setTextElideMode(Qt.TextElideMode.ElideMiddle)
    widget.setView(view)


class _SettingsInfoButton(QToolButton):
    """Keyboard-operable help with a pointer-accessible hover popup."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._help_menu: QMenu | None = None
        self._hover_help: QFrame | None = None
        self._help_sources: dict[int, QWidget] = {}
        self._hover_close_timer = QTimer(self)
        self._hover_close_timer.setSingleShot(True)
        self._hover_close_timer.setInterval(180)
        self._hover_close_timer.timeout.connect(self._close_hover_if_outside)
        self._hover_focus_timer = QTimer(self)
        self._hover_focus_timer.setSingleShot(True)
        self._hover_focus_timer.setInterval(0)
        self._hover_focus_timer.timeout.connect(self._close_hover_if_focus_left)

    def event(self, event: QEvent) -> bool:
        if event.type() == QEvent.Type.ToolTip:
            if self._help_menu is None or not self._help_menu.isVisible():
                if self._hover_help is not None and self._hover_help.isVisible():
                    self._hover_close_timer.stop()
                    event.accept()
                    return True
                self._close_hover_help()
                popup = QFrame(self, Qt.WindowType.ToolTip)
                popup.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)
                popup.setObjectName("settingsHelpPopup")
                layout = QVBoxLayout(popup)
                set_metric(layout, "setContentsMargins", 1, 1, 1, 1)
                layout.addWidget(_help_content(self, popup, self.toolTip()))
                popup.adjustSize()
                position = self.mapToGlobal(QPoint(0, self.height() + dp(Spacing.XS)))
                screen = self.screen().availableGeometry().adjusted(4, 4, -4, -4)
                position.setX(max(screen.left(), min(position.x(), screen.right() - popup.width() + 1)))
                position.setY(max(screen.top(), min(position.y(), screen.bottom() - popup.height() + 1)))
                popup.move(position)
                self._hover_help = popup
                app = QApplication.instance()
                if app is not None:
                    app.installEventFilter(self)
                popup.show()
            event.accept()
            return True
        if event.type() == QEvent.Type.Leave:
            self._hover_close_timer.start()
        elif event.type() == QEvent.Type.Enter:
            self._hover_close_timer.stop()
        elif event.type() in {QEvent.Type.Hide, QEvent.Type.MouseButtonPress}:
            self._close_hover_help()
        return super().event(event)

    def watch_tooltip_source(self, widget: QWidget) -> None:
        sources = self._help_sources
        key = id(widget)
        if key in sources:
            return
        sources[key] = widget
        # This callback only touches Python state, even if the button dies first.
        widget.destroyed.connect(lambda _object=None, sources=sources, key=key: sources.pop(key, None))
        widget.installEventFilter(self)

    def _owns_hover_widget(self, widget: object) -> bool:
        popup = self._hover_help
        return isinstance(widget, QWidget) and (
            widget is self
            or id(widget) in self._help_sources
            or (popup is not None and (widget is popup or popup.isAncestorOf(widget)))
        )

    def _close_hover_if_outside(self) -> None:
        popup = self._hover_help
        if popup is None:
            return
        position = QCursor.pos()
        if any(
            source.isVisible() and source.rect().contains(source.mapFromGlobal(position))
            for source in (self, *self._help_sources.values())
        ) or popup.frameGeometry().contains(position):
            return
        self._close_hover_help()

    def _close_hover_if_focus_left(self) -> None:
        if not self._owns_hover_widget(QApplication.focusWidget()):
            self._close_hover_help()

    def _close_hover_help(self) -> None:
        # Clear the pointer before hide events can re-enter the global filter.
        popup = getattr(self, "_hover_help", None)
        if popup is not None:
            self._hover_help = None
            self._hover_close_timer.stop()
            self._hover_focus_timer.stop()
            app = QApplication.instance()
            if app is not None:
                app.removeEventFilter(self)
            popup.hide()
            popup.deleteLater()

    def eventFilter(self, watched, event: QEvent) -> bool:
        popup = self._hover_help
        if popup is not None:
            owned = self._owns_hover_widget(watched)
            if event.type() == QEvent.Type.Enter and owned:
                self._hover_close_timer.stop()
            elif event.type() == QEvent.Type.Leave and owned:
                self._hover_close_timer.start()
            elif event.type() == QEvent.Type.MouseButtonPress and not (
                isinstance(watched, QWidget) and (watched is popup or popup.isAncestorOf(watched))
            ):
                self._close_hover_help()
            elif event.type() == QEvent.Type.FocusOut and owned:
                self._hover_focus_timer.start()
            elif event.type() == QEvent.Type.ApplicationDeactivate or (
                (event.type() in {QEvent.Type.Hide, QEvent.Type.WindowDeactivate} and watched is self.window())
                or (event.type() == QEvent.Type.Hide and owned)
            ):
                self._close_hover_help()
            elif (
                isinstance(event, QKeyEvent)
                and event.type() == QEvent.Type.KeyPress
                and event.key() == Qt.Key.Key_Escape
            ):
                self._close_hover_help()
                return True
        if id(watched) in self._help_sources and event.type() == QEvent.Type.ToolTip:
            return self.event(event)
        return super().eventFilter(watched, event)

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if not event.isAutoRepeat():
                self.click()
            event.accept()
            return
        super().keyPressEvent(event)


def _help_content(button: QWidget, parent: QWidget, text: str) -> QScrollArea:
    """Bound both dimensions and keep long help reachable by scrolling."""
    available = button.screen().availableGeometry()
    width = min(420, max(1, available.width() - 32))
    scroll = QScrollArea(parent)
    scroll.setFrameShape(QFrame.Shape.NoFrame)
    scroll.setWidgetResizable(True)
    scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
    label = WrappingLabel(text, scroll)
    label.setObjectName("settingsHelpPopupText")
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    set_metric(label, "setContentsMargins", Spacing.SM, Spacing.SM, Spacing.SM, Spacing.SM)
    label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
    label.resize(width - 20, 1)
    label.sync_wrapped_height()
    scroll.setWidget(label)
    scroll.setFixedSize(width, min(label.minimumHeight() + 2, max(1, min(480, available.height() - 40))))
    return scroll


def _show_info_popup(button: _SettingsInfoButton, text: str) -> None:
    """Show bounded plain-text help; QMenu keeps it on the active screen."""
    button._close_hover_help()
    menu = button._help_menu
    if menu is not None:
        if menu.isVisible():
            menu.close()
            return
        menu.clear()
    else:
        menu = QMenu(button)
        menu.setObjectName("settingsHelpPopup")
        button._help_menu = menu
        menu.aboutToHide.connect(lambda: button.setFocus(Qt.FocusReason.PopupFocusReason))
    action = QWidgetAction(menu)
    content = _help_content(button, menu, text)
    action.setDefaultWidget(content)
    menu.addAction(action)
    menu.popup(button.mapToGlobal(QPoint(0, button.height() + dp(Spacing.XS))))
    content.setFocus(Qt.FocusReason.PopupFocusReason)


def _create_info_button(
    tooltip: str,
    parent: QWidget | None = None,
    *,
    accessible_name: str = "",
) -> _SettingsInfoButton:
    """Create one shared, focusable settings help affordance."""
    btn = _SettingsInfoButton(parent)
    btn.setObjectName(SETTINGS_INFO_BUTTON_OBJECT_NAME)
    btn.setAutoRaise(True)
    set_metric(btn, "setFixedSize", 30, 30)
    btn.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
    btn.setToolTip(tooltip)
    btn.setAccessibleName(accessible_name or tooltip)
    btn.setAccessibleDescription(tooltip)
    icon = load_svg_icon("info.svg")
    set_metric(btn, "setIconSize", QSize(17, 17))
    if icon is not None and not icon.isNull():
        btn.setIcon(icon)
    else:
        btn.setText("i")
    btn.clicked.connect(lambda _checked=False, owner=btn, text=tooltip: _show_info_popup(owner, text))
    return btn


class BaseSettingsTab(QWidget):
    """Base class for settings tab pages.

    Provides helpers for building form-based UI and binding to the
    SettingsViewModel.  Subclasses override ``_create_interface()``.
    """

    section_requested = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("settingsTabRoot")
        self._field_rows: list[FormRow] = []

        root_layout = QVBoxLayout(self)
        set_metric(root_layout, "setContentsMargins", SPACING_SM, 0, 0, 0)
        set_metric(root_layout, "setSpacing", SPACING_SM)

        self._tab_title = QLabel("", self)
        self._tab_title.setObjectName("settingsTabTitle")
        self._tab_title.setVisible(False)
        root_layout.addWidget(self._tab_title)

        # Tab-level description (hidden by default; subclasses call set_tab_description)
        self._tab_desc = WrappingLabel("", self)
        self._tab_desc.setTextFormat(Qt.TextFormat.PlainText)
        self._tab_desc.setObjectName("settingsTabDescription")
        self._tab_desc.setProperty("settingsRole", "tabDescription")
        self._tab_desc.setWordWrap(True)
        self._tab_desc.setVisible(False)

        self._scroll_area = QScrollArea(self)
        self._scroll_area.setObjectName("settingsTabScrollArea")
        self._scroll_area.setWidgetResizable(True)
        self._scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        # Reserve the scrollbar gutter so crossing the responsive breakpoint
        # cannot leave the page stuck in its taller layout after widening.
        self._scroll_area.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        root_layout.addWidget(self._scroll_area, 1)

        self._scroll_container = QWidget(self._scroll_area)
        self._scroll_container.setObjectName("settingsTabScrollContainer")
        self._scroll_container.setMinimumWidth(0)
        self._scroll_container.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self._scroll_layout = QVBoxLayout(self._scroll_container)
        set_metric(self._scroll_layout, "setContentsMargins", SPACING_MD, SPACING_MD, SPACING_MD, SPACING_MD)
        set_metric(self._scroll_layout, "setSpacing", Spacing.CARD_GAP)
        self._scroll_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        self._scroll_layout.addWidget(self._tab_desc)
        self._scroll_area.setWidget(self._scroll_container)

        self._create_interface()
        for control in self.findChildren(QWidget):
            if isinstance(control, QLineEdit) and isinstance(control.parentWidget(), QAbstractSpinBox):
                continue
            if isinstance(control, (QPushButton, QComboBox, QLineEdit, QSpinBox, QDoubleSpinBox)):
                set_metric(control, "setMinimumHeight", Sizing.CONTROL_HEIGHT)
            if isinstance(control, QPushButton):
                control.setMinimumWidth(max(control.minimumWidth(), dp(Sizing.BUTTON_MIN_WIDTH)))

    def set_tab_description(self, text: str) -> None:
        """Set the introduction that scrolls with the page's settings."""
        self._tab_desc.setText(text)
        self._tab_desc.setVisible(bool(text.strip()))

    def set_tab_title(self, text: str) -> None:
        """Set the persistent page heading paired with sidebar navigation."""
        self._tab_title.setText(text)
        self._tab_title.setVisible(bool(text.strip()))

    # ── UI-building helpers ─────────────────────────────────────────────────

    def add_section(self, title: str) -> tuple[QGroupBox, QFormLayout]:
        """Add a titled section and return (group, form)."""
        group = QGroupBox(title, self._scroll_container)
        group.setObjectName("settingsSectionGroup")
        section_form = self._make_form(group)
        group.setLayout(section_form)
        self._scroll_layout.addWidget(group)
        return group, section_form

    def add_settings_card(
        self,
        title: str,
        description: str = "",
        *,
        object_name: str | None = None,
    ) -> tuple[QWidget, QFormLayout]:
        """Add a card-style settings block."""
        card = PanelCard(title, self._scroll_container)
        card.setObjectName(object_name or "settingsSectionCard")
        card.setProperty("settingsRole", "settingsCard")

        layout = card.content_layout

        desc = description.strip()
        if desc:
            desc_label = WrappingLabel(desc, card)
            desc_label.setTextFormat(Qt.TextFormat.PlainText)
            desc_label.setObjectName("settingsCardDescription")
            desc_label.setWordWrap(True)
            layout.addWidget(desc_label)

        form = self._make_form()
        layout.addLayout(form)

        self._scroll_layout.addWidget(card)
        return card, form

    def add_settings_link(self, form: QFormLayout, text: str, section: str, *, object_name: str) -> QPushButton:
        """Link to the page that owns a shared setting without duplicating it."""
        button = ActionButton(text, self._scroll_container)
        button.setObjectName(object_name)
        button.setAutoDefault(False)
        button.clicked.connect(lambda _checked=False: self.section_requested.emit(section))
        form.addRow(button)
        return button

    @staticmethod
    def add_form_row(form: QFormLayout, label_text: str, widget: QWidget, tooltip: str | None = None) -> QWidget | None:
        """Add a label+widget row to a form layout."""
        effective_tooltip = tooltip or widget.toolTip()
        if effective_tooltip:
            widget.setToolTip(effective_tooltip)
        if isinstance(widget, QCheckBox):
            if label_text.strip() and not widget.text():
                widget.setText(label_text)
            form.addRow(widget)
            return None
        if not label_text.strip():
            form.addRow(widget)
            return None
        suffix = _create_info_button(effective_tooltip, accessible_name=label_text) if effective_tooltip else None
        peers = form.alignment_group if isinstance(form, _SettingsFormLayout) else None
        row = FormRow(
            label_text, widget, label_suffix=suffix, alignment_group=peers, minimum_label_height=CONTROL_HEIGHT
        )
        if suffix is not None:
            QWidget.setTabOrder(widget, suffix)
            suffix.watch_tooltip_source(widget)
            suffix.watch_tooltip_source(row.label)
        if peers is not None:
            peers.append(row)
        if isinstance(form, _SettingsFormLayout):
            form.field_rows.append(row)
        row.setObjectName("settingsFormRow")
        row.content_layout.setAlignment(row.label_container, Qt.AlignmentFlag.AlignTop)
        row.label.setTextFormat(Qt.TextFormat.PlainText)
        row.label.setProperty("settingsRole", "fieldLabel")
        if not widget.accessibleName():
            widget.setAccessibleName(label_text)
        widget.setMinimumWidth(0)
        if isinstance(widget, (QComboBox, QLineEdit, QSpinBox, QDoubleSpinBox)):
            _apply_control_height(widget)
        if effective_tooltip:
            row.label.setToolTip(effective_tooltip)
        form.addRow(row)
        return row.label

    @staticmethod
    def add_form_description(form: QFormLayout, text: str) -> QLabel:
        """Add a full-width description row."""
        label = WrappingLabel(text)
        label.setTextFormat(Qt.TextFormat.PlainText)
        label.setWordWrap(True)
        label.setProperty("class", "secondary")
        label.setProperty("settingsRole", "sectionDescription")
        form.addRow(label)
        return label

    # ── Widget factory helpers ──────────────────────────────────────────────

    def create_checkbox(
        self,
        text: str,
        tooltip: str | None = None,
        default: bool = False,
        *,
        object_name: str | None = None,
    ) -> QCheckBox:
        """Create a checkbox with standard styling hook."""
        cb = SettingsCheckBox(text, self._scroll_container)
        if object_name:
            cb.setObjectName(object_name)
        if tooltip:
            cb.setToolTip(tooltip)
        cb.setChecked(default)
        return cb

    def create_settings_toggle(self, text: str, tooltip: str | None = None, default: bool = False) -> QCheckBox:
        """Create a toggle checkbox with the unified settings object name."""
        return self.create_checkbox(text, tooltip, default=default, object_name=SETTINGS_TOGGLE_OBJECT_NAME)

    def _create_toggle_with_info(self, text: str, tooltip: str) -> tuple[QWidget, QCheckBox]:
        """Keep help next to the label, allowing long checkboxes to wrap."""
        container = QWidget(self._scroll_container)
        layout = QHBoxLayout(container)
        layout.setContentsMargins(0, 0, 0, 0)
        set_metric(layout, "setSpacing", Spacing.CONTROL_GAP)
        checkbox = self.create_settings_toggle(text, tooltip)
        policy = checkbox.sizePolicy()
        policy.setHorizontalPolicy(QSizePolicy.Policy.Preferred)
        checkbox.setSizePolicy(policy)
        layout.addWidget(checkbox)
        if tooltip:
            info = _create_info_button(tooltip, container, accessible_name=text)
            layout.addWidget(info, 0, Qt.AlignmentFlag.AlignVCenter)
            info.watch_tooltip_source(checkbox)
        layout.addStretch(1)
        return container, checkbox

    def create_combobox(
        self, items: list[tuple[str, Any]], tooltip: str | None = None, default_data: Any = None
    ) -> QComboBox:
        """Create a combobox with items (label, data) tuples."""
        cb = ScrollSafeComboBox(self._scroll_container)
        _prepare_combo(cb)
        if tooltip:
            cb.setToolTip(tooltip)
        for label, data in items:
            cb.addItem(label, data)
            if tooltip:
                cb.setItemData(cb.count() - 1, tooltip, Qt.ItemDataRole.ToolTipRole)
        if default_data is not None:
            self.set_combo_data(cb, default_data)
        return cb

    def create_spinbox(self, minimum: int, maximum: int, tooltip: str | None = None, default: int = 0) -> QSpinBox:
        """Create a spinbox."""
        sb = ScrollSafeSpinBox(self._scroll_container)
        sb.setRange(minimum, maximum)
        if tooltip:
            sb.setToolTip(tooltip)
        sb.setValue(default)
        _apply_control_height(sb)
        return sb

    def create_double_spinbox(
        self,
        minimum: float,
        maximum: float,
        tooltip: str | None = None,
        default: float = 1.0,
        decimals: int = 2,
        single_step: float = 0.05,
    ) -> QDoubleSpinBox:
        """Create a double spinbox."""
        sb = ScrollSafeDoubleSpinBox(self._scroll_container)
        sb.setRange(minimum, maximum)
        sb.setDecimals(decimals)
        sb.setSingleStep(single_step)
        if tooltip:
            sb.setToolTip(tooltip)
        sb.setValue(default)
        _apply_control_height(sb)
        return sb

    # ── ComboBox helper methods ─────────────────────────────────────────────

    @staticmethod
    def set_combo_data(combo: QComboBox, data: Any) -> bool:
        """Select a combo item by its data value."""
        for i in range(combo.count()):
            if combo.itemData(i) == data:
                combo.setCurrentIndex(i)
                return True
        return False

    @staticmethod
    def get_combo_data(combo: QComboBox) -> Any:
        """Get the data value of the currently selected combo item."""
        return combo.currentData()

    # ── Internal helpers ────────────────────────────────────────────────────

    def _make_form(self, parent: QWidget | None = None) -> QFormLayout:
        form = _SettingsFormLayout(self._field_rows, parent)
        form.setContentsMargins(0, 0, 0, 0)
        set_metric(form, "setVerticalSpacing", Spacing.FORM_ROW_GAP)
        set_metric(form, "setHorizontalSpacing", SPACING_MD)
        form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        return form

    def _create_interface(self) -> None:
        """Override in subclasses to build the tab UI."""
        raise NotImplementedError


# ── DynamicSettingsTab ──────────────────────────────────────────────────────


class DynamicSettingsTab(BaseSettingsTab):
    """Form-driven settings tab built from a schema dict.

    Usage::

        class MyTab(DynamicSettingsTab):
            def __init__(self, parent, ...):
                schema = [
                    {"title": "Section", "presentation": "card", "fields": [
                        {"key": "my_key", "type": "checkbox", "text": "Label"},
                    ]},
                ]
                super().__init__(parent, config_name="...", section_name="...",
                                 form_schema=schema)
    """

    def __init__(
        self,
        parent: QWidget | None,
        config_name: str,
        section_name: str,
        form_schema: list[dict[str, Any]],
    ) -> None:
        self._config_name = config_name
        self._section_name = section_name
        self._form_schema = form_schema
        self._widgets: dict[str, QWidget] = {}
        self._initial_values: dict[str, Any] = {}
        super().__init__(parent)
        self._load_initial_values()
        # Connect widget signals to ViewModel if a ViewModel is available
        # (set by subclass as self._vm before calling super().__init__)
        self._connect_widgets_to_vm()

    @property
    def config_name(self) -> str:
        return self._config_name

    @property
    def section_name(self) -> str:
        return self._section_name

    @property
    def widgets(self) -> dict[str, QWidget]:
        return dict(self._widgets)

    def _create_interface(self) -> None:
        for section in self._form_schema:
            title = str(section.get("title", "") or "")
            section_desc = str(section.get("description", "") or "").strip()
            presentation = str(section.get("presentation", "section") or "section").strip().lower()

            if presentation == "card":
                _card, form = self.add_settings_card(title, section_desc)
            else:
                _group, form = self.add_section(title)
                if section_desc:
                    self.add_form_description(form, section_desc)

            for field in section.get("fields", []):
                key = field["key"]
                widget_type = field["type"]
                label_text = field.get("label", "")
                tooltip = field.get("tooltip", "")

                if widget_type == "description":
                    label = self.add_form_description(form, str(field.get("text", "") or ""))
                    if field.get("object_name"):
                        label.setObjectName(str(field["object_name"]))
                    continue

                widget: QWidget | None = None
                if widget_type == "checkbox":
                    widget = self.create_checkbox(field.get("text", ""), tooltip)
                elif widget_type == "combobox":
                    widget = self.create_combobox(field.get("items", []), tooltip)
                elif widget_type == "spinbox":
                    widget = self.create_spinbox(field.get("min", 0), field.get("max", 100), tooltip)
                elif widget_type == "text":
                    text_widget = QLineEdit(self._scroll_container)
                    if tooltip:
                        text_widget.setToolTip(tooltip)
                    widget = text_widget

                if widget is not None:
                    self._widgets[key] = widget
                    if field.get("unit_key"):
                        unit = self.create_combobox(field["units"])
                        unit.setProperty("compactUnit", True)
                        unit.setMinimumContentsLength(2)
                        unit.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
                        self._widgets[field["unit_key"]] = unit
                        inline = ChoiceGroup(self._scroll_container, horizontal=True, spacing=Spacing.CONTROL_GAP)
                        inline.content_layout.addWidget(widget, 1)
                        inline.content_layout.addWidget(unit)
                        self.add_form_row(form, label_text, inline, tooltip)
                    else:
                        self.add_form_row(form, label_text, widget, tooltip)

    def _connect_widgets_to_vm(self) -> None:
        """Connect widget signals to the ViewModel for dirty tracking.

        If the subclass set ``self._vm`` before calling super().__init__(),
        widget changes will be forwarded to the ViewModel.
        """
        vm = getattr(self, "_vm", None)
        if vm is None or not hasattr(vm, "set_field"):
            return
        # Map section_name to ViewModel section constant
        from ...view_models.settings_vm import SECTION_CONVERSION_DEFAULTS

        section = SECTION_CONVERSION_DEFAULTS
        category = self._section_name
        set_conversion_default = getattr(vm, "set_conversion_default", None)

        for key, widget in self._widgets.items():
            if callable(set_conversion_default) and section == SECTION_CONVERSION_DEFAULTS:
                if isinstance(widget, QCheckBox):
                    widget.toggled.connect(
                        lambda checked, k=key, cat=category: vm.set_conversion_default(cat, k, checked)
                    )
                elif isinstance(widget, QComboBox):
                    widget.currentIndexChanged.connect(
                        lambda _idx, k=key, w=widget, cat=category: vm.set_conversion_default(cat, k, w.currentData())
                    )
                elif isinstance(widget, QSpinBox):
                    widget.valueChanged.connect(lambda val, k=key, cat=category: vm.set_conversion_default(cat, k, val))
                elif isinstance(widget, QLineEdit):
                    widget.textChanged.connect(lambda txt, k=key, cat=category: vm.set_conversion_default(cat, k, txt))
            elif isinstance(widget, QCheckBox):
                widget.toggled.connect(lambda checked, k=key: vm.set_field(section, k, checked))
            elif isinstance(widget, QComboBox):
                widget.currentIndexChanged.connect(
                    lambda _idx, k=key, w=widget: vm.set_field(section, k, w.currentData())
                )
            elif isinstance(widget, QSpinBox):
                widget.valueChanged.connect(lambda val, k=key: vm.set_field(section, k, val))
            elif isinstance(widget, QLineEdit):
                widget.textChanged.connect(lambda txt, k=key: vm.set_field(section, k, txt))

    def load_values_from_dict(self, data: dict[str, Any]) -> None:
        """Load values from a data dict into widgets (signals blocked)."""
        # Block all widget signals during bulk load
        for widget in self._widgets.values():
            widget.blockSignals(True)
        try:
            for key, widget in self._widgets.items():
                if key not in data:
                    continue
                val = data[key]
                if isinstance(widget, QCheckBox):
                    widget.setChecked(bool(val))
                elif isinstance(widget, QComboBox):
                    self.set_combo_data(widget, val)
                elif isinstance(widget, QSpinBox):
                    widget.setValue(int(val))
                elif isinstance(widget, QLineEdit):
                    widget.setText(str(val))
        finally:
            for widget in self._widgets.values():
                widget.blockSignals(False)

    def collect_values(self) -> dict[str, Any]:
        """Collect current widget values into a dict."""
        result: dict[str, Any] = {}
        for key, widget in self._widgets.items():
            if isinstance(widget, QCheckBox):
                result[key] = widget.isChecked()
            elif isinstance(widget, QComboBox):
                result[key] = self.get_combo_data(widget)
            elif isinstance(widget, QSpinBox):
                result[key] = widget.value()
            elif isinstance(widget, QLineEdit):
                result[key] = widget.text()
        return result

    def _load_initial_values(self) -> None:
        self._initial_values = {key: self._extract_value(widget) for key, widget in self._widgets.items()}

    def get_changed_settings(self) -> dict[str, dict[str, Any]]:
        """Return only the changed values (old/new pairs)."""
        changes: dict[str, dict[str, Any]] = {}
        for key, widget in self._widgets.items():
            current = self._extract_value(widget)
            initial = self._initial_values.get(key)
            if current != initial:
                changes[key] = {"old": initial, "new": current}
        return changes

    @staticmethod
    def _extract_value(widget: QWidget) -> Any:
        if isinstance(widget, QCheckBox):
            return widget.isChecked()
        if isinstance(widget, QComboBox):
            return widget.currentData()
        if isinstance(widget, QSpinBox):
            return widget.value()
        if isinstance(widget, QLineEdit):
            return widget.text()
        return None
