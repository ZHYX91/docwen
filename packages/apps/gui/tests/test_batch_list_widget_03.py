"""Focused tests split from test_batch_list_widget.py."""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from ._batch_list_widget_support import (
    BatchEntryItemWidget,
    BatchList,
    BatchListViewModel,
    QApplication,
    QEvent,
    Qt,
    WrapRowLayout,
    _add_synthetic,
    _t,
)
from ._batch_list_widget_support import (
    populated_widget as populated_widget,
)

pytestmark = pytest.mark.gui
from ._batch_list_widget_support import (
    vm as vm,
)
from ._batch_list_widget_support import (
    widget as widget,
)


class TestFilter:
    @pytest.mark.parametrize("count", [10, 50])
    def test_batch_status_reprojects_mtime_once_and_reads_external_changes(
        self, widget: BatchList, vm: BatchListViewModel, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, count: int
    ) -> None:
        files = [tmp_path / f"{index}.docx" for index in range(count)]
        for index, source in enumerate(files):
            source.touch()
            os.utime(source, (1700000000, 1700000000 + index))
        paths, failed = _add_synthetic(vm, [str(source) for source in files])
        assert not failed and len(paths) == count
        vm.set_sort_state("mtime")
        vm.set_status_filter("pending")
        model = widget._tabs["document"].projection
        assert list(model.rows) == paths

        calls: list[Path] = []
        original = Path.stat

        def track(source: Path, *args, **kwargs):
            if source.parent == tmp_path:
                calls.append(source)
            return original(source, *args, **kwargs)

        monkeypatch.setattr(Path, "stat", track)
        notifications: list[tuple[str, ...]] = []
        vm.status_changed.connect(notifications.append)
        with vm.batch_status_changes():
            for path in paths:
                vm.set_file_status(path, "processing", operation_id="batch")
        assert notifications == [tuple(paths)]
        assert not model.rows
        assert calls == files

        os.utime(files[0], (1700000100, 1700000100))
        calls.clear()
        vm.set_status_filter("processing")
        assert list(model.rows) == paths[1:] + paths[:1]
        assert calls == files

    def test_loaded_categories_survive_filter_and_single_category_has_no_tabs(self, qapp: QApplication) -> None:
        vm = BatchListViewModel()
        _add_synthetic(vm, ["/test/pending.docx"])
        widget = BatchList(view_model=vm)
        try:
            assert widget.category_pivot.isHidden()
            assert widget._category_selector.isHidden()
            _add_synthetic(vm, ["/test/failed.pdf"])
            vm.set_file_status("/test/failed.pdf", "failed", error_message="boom")
            vm.activate_tab("document")
            vm.set_status_filter("failed")
            assert widget._present_categories() == ["document", "layout"]
            assert widget._category_selector.count() == 2
            assert vm.current_category == "document"
            assert not widget._pivot_items["document"].isHidden()
            assert widget._pivot_items["text"].isHidden()
        finally:
            widget.deleteLater()

    def test_filter_button_exists(self, populated_widget: BatchList) -> None:
        assert populated_widget.filter_button is not None

    def test_set_filter_via_viewmodel(self, populated_widget: BatchList) -> None:
        vm = populated_widget.view_model
        vm.set_status_filter("failed")
        assert vm.active_filter == "failed"

    def test_filter_moves_current_file_to_visible_entry(self, qapp: QApplication) -> None:
        vm = BatchListViewModel()
        pending = "/test/pending.docx"
        failed = "/test/failed.docx"
        _add_synthetic(vm, [pending, failed])
        vm.set_file_status(failed, "failed", error_message="boom")
        widget = BatchList(view_model=vm)
        try:
            vm.activate_tab("document")
            list_widget = widget._tabs["document"]
            list_widget.setCurrentIndex(list_widget.model().index(0, 0))
            assert widget.get_current_file() == pending

            vm.set_status_filter("failed")

            assert widget.get_current_file() == failed
            assert list_widget.currentIndex().isValid()
            assert list_widget.model().rowCount() == 1
        finally:
            widget.deleteLater()

    def test_active_filter_tracks_added_files_and_status_changes(self, qapp: QApplication) -> None:
        vm = BatchListViewModel()
        first, second = "/test/b.docx", "/test/a.docx"
        _add_synthetic(vm, [first])
        widget = BatchList(view_model=vm)
        try:
            vm.set_sort_state("name", True)
            vm.set_status_filter("failed")
            _add_synthetic(vm, [second])
            rows = widget._tabs["document"]
            assert vm.get_files_for_category("document") == [second, first]
            assert rows.model().rowCount() == 0
            vm.set_file_status(first, "failed")
            assert rows.model().rowCount() == 1 and widget.get_current_file() == first
            vm.set_file_status(second, "failed")
            assert rows.model().rowCount() == 2
            vm.set_file_status(first, "pending")
            assert rows.model().rowCount() == 1 and widget.get_current_file() == second
            vm.set_file_status(second, "completed")
            assert rows.model().rowCount() == 0
            assert widget.get_current_file() is None
        finally:
            widget.deleteLater()

    def test_reorder_buttons_respect_visible_filter(self, qapp: QApplication) -> None:
        vm = BatchListViewModel()
        pending = "/test/pending.docx"
        failed = "/test/failed.docx"
        _add_synthetic(vm, [pending, failed])
        vm.set_file_status(failed, "failed", error_message="boom")
        widget = BatchList(view_model=vm)
        try:
            vm.activate_tab("document")
            list_widget = widget._tabs["document"]
            list_widget.setCurrentIndex(list_widget.model().index(0, 0))

            vm.set_status_filter("failed")
            widget._update_reorder_buttons()

            assert widget.get_current_file() == failed
            assert not widget.move_up_button.isEnabled()
            assert not widget.move_down_button.isEnabled()
        finally:
            widget.deleteLater()


class TestSortWidget:
    def test_readmission_reorders_visible_files_without_losing_selection(self, qapp: QApplication) -> None:
        from docwen_core.models.file_ref import FileRef

        vm = BatchListViewModel()
        first, second = "/batch/first.docx", "/batch/second.docx"
        _add_synthetic(vm, [first, second])
        widget = BatchList(view_model=vm)
        try:
            vm.set_sort_state("size", True)
            assert widget.select_file(first)
            vm.refresh_admission(FileRef(path=first, format="docx", category="document", size_bytes=63))
            rows = widget._tabs["document"]
            assert vm.get_files_for_category("document") == [second, first]
            assert [rows.model().index(i, 0).data(Qt.ItemDataRole.UserRole) for i in range(2)] == [second, first]
            assert widget.get_current_file() == first
        finally:
            widget.deleteLater()

    def test_sort_button_exists(self, populated_widget: BatchList) -> None:
        assert populated_widget.sort_button is not None

    def test_custom_order_disables_direction_and_restores_manual_sequence(self, widget: BatchList, monkeypatch) -> None:
        from PySide6.QtWidgets import QMenu

        vm = widget.view_model
        a, b, c = _add_synthetic(vm, ["/test/a.pdf", "/test/b.pdf", "/test/c.pdf"])[0]
        vm.activate_tab("layout")
        manual = [b, a, c]
        vm.reorder_manual("layout", manual)
        vm.set_sort_state("name", False)
        assert vm.get_files() == [c, b, a]

        def choose(menu, _position):
            directions = [action for action in menu.actions() if isinstance(action.data(), bool)]
            assert len(directions) == 2
            if vm.sort_key == "name":
                assert all(action.isEnabled() for action in directions)
                assert [action.data() for action in directions if action.isChecked()] == [False]
                return next(action for action in menu.actions() if action.data() == "custom")
            assert all(not action.isEnabled() and not action.isChecked() for action in directions)
            return None

        class InspectMenu(QMenu):
            def exec(self, position):
                return choose(self, position)

        monkeypatch.setitem(widget._show_sort_menu.__func__.__globals__, "QMenu", InspectMenu)
        widget._show_sort_menu()
        assert vm.get_sort_state() == ("custom", True)
        widget._show_sort_menu()
        model = widget._tabs["layout"].model()
        assert [model.index(i, 0).data(Qt.ItemDataRole.UserRole) for i in range(model.rowCount())] == manual
        assert vm.get_files() == vm.get_aggregate_file_list("merge_pdfs") == manual

    def test_set_sort_via_viewmodel(self, populated_widget: BatchList) -> None:
        vm = populated_widget.view_model
        vm.set_sort_state("name", False)
        assert vm.sort_key == "name"
        assert vm.sort_ascending is False

    def test_sort_button_updates_after_manual_reorder(self, qapp: QApplication) -> None:
        vm = BatchListViewModel()
        _add_synthetic(vm, ["/test/a.docx", "/test/b.docx"])
        widget = BatchList(view_model=vm)
        try:
            vm.activate_tab("document")
            list_widget = widget._tabs["document"]

            vm.set_sort_state("name", False)
            assert _t("components.file_drop.batch_list.sort_name") in widget.sort_button.text()

            list_widget.setCurrentIndex(list_widget.model().index(0, 0))
            assert widget._move_current_item_down() is True

            assert vm.sort_key == "custom"
            assert _t("components.file_drop.batch_list.sort_custom") in widget.sort_button.text()
        finally:
            widget.deleteLater()


class TestMoveReorder:
    def test_reorder_buttons_expose_keyboard_shortcuts(self, populated_widget: BatchList) -> None:
        assert "Ctrl+↑" in populated_widget.move_up_button.toolTip()
        assert "Ctrl+↓" in populated_widget.move_down_button.toolTip()
        assert populated_widget.move_up_button.accessibleDescription() == populated_widget.move_up_button.toolTip()
        assert populated_widget.move_down_button.accessibleDescription() == populated_widget.move_down_button.toolTip()

    def test_move_up_disabled_for_first_item(self, populated_widget: BatchList) -> None:
        # File order: doc.docx, sheet.xlsx, img.png, layout.pdf, readme.md, book.epub
        # Current tab is text (after adding, first tab got focus)
        list_widget = populated_widget._tabs[populated_widget._vm.current_category]
        if list_widget.model().rowCount() >= 2:
            list_widget.setCurrentIndex(list_widget.model().index(0, 0))
            populated_widget._update_reorder_buttons()
            assert not populated_widget.move_up_button.isEnabled()
            assert populated_widget.move_down_button.isEnabled() or list_widget.model().rowCount() <= 1

    def test_move_down_disabled_for_last_item(self, populated_widget: BatchList) -> None:
        list_widget = populated_widget._tabs[populated_widget._vm.current_category]
        count = list_widget.model().rowCount()
        if count >= 2:
            list_widget.setCurrentIndex(list_widget.model().index(count - 1, 0))
            populated_widget._update_reorder_buttons()
            assert populated_widget.move_up_button.isEnabled()
            assert not populated_widget.move_down_button.isEnabled()

    @pytest.mark.parametrize(
        ("row", "key", "expected"),
        [
            (1, Qt.Key.Key_Up, 0),
            (0, Qt.Key.Key_Down, 1),
            (0, Qt.Key.Key_Up, 0),
            (1, Qt.Key.Key_Down, 1),
        ],
    )
    def test_keyboard_moves_keep_selection_and_markers(self, widget, vm, qtbot, row, key, expected):
        paths = ["/test/a.docx", "/test/b.docx"]
        _add_synthetic(vm, paths)
        view = widget._tabs["document"]
        assert widget.select_file(paths[row])
        qtbot.keyClick(view, key, modifier=Qt.KeyboardModifier.ControlModifier)
        assert view.currentIndex().row() == expected
        assert widget.get_current_file() == paths[row]
        assert widget._details.status_button.text() == str(expected + 1)
        for index, path in enumerate(vm.get_files_for_category("document")):
            item = view.model().index(index, 0)
            assert item.data(Qt.ItemDataRole.UserRole) == path
            assert item.data(Qt.ItemDataRole.AccessibleTextRole).startswith(f"{index + 1}. ")


class TestContextMenu:
    def test_build_reset_targets(self, populated_widget: BatchList) -> None:
        """Verify reset target building does not crash."""
        category = populated_widget._vm.current_category
        selected, category_failed = populated_widget._vm.build_reset_targets(category, [])
        assert isinstance(selected, list)
        assert isinstance(category_failed, list)


class TestSelection:
    def test_selection_changed_signal(self, widget: BatchList, vm: BatchListViewModel) -> None:
        first, second = "/test/first.docx", "/test/second.docx"
        _add_synthetic(vm, [first, second])
        assert widget.select_file(first)
        assert widget.get_current_file() == first
        selections: list[str | None] = []
        widget.selection_changed.connect(selections.append)

        widget._tabs["document"].setCurrentIndex(widget._tabs["document"].model().index(1, 0))

        assert widget.get_current_file() == second
        assert selections and selections[-1] == second

    def test_select_file_respects_native_separators(self, qapp: QApplication, vm: BatchListViewModel) -> None:
        stored_path = "C:/Users/Example/Documents/report.docx"
        raw_path = r"C:\Users\Example\Documents\report.docx"
        _add_synthetic(vm, [stored_path])
        w = BatchList(view_model=vm)
        try:
            assert w.select_file(raw_path) is (os.name == "nt")
            assert w.select_file(stored_path)
            assert w.get_current_file() == stored_path
        finally:
            w.deleteLater()


class TestEntryActionSignal:
    def test_entry_action_requested_emitted(self, populated_widget: BatchList) -> None:
        emitted: list[tuple] = []
        populated_widget.entry_action_requested.connect(lambda k, p: emitted.append((k, p)))
        populated_widget._handle_entry_action("test_key", "/test/path")
        assert len(emitted) == 1
        assert emitted[0] == ("test_key", "/test/path")

    def test_reset_failed_handled_internally(self, vm: BatchListViewModel) -> None:
        _add_synthetic(vm, ["/test/unique_file.docx"])
        vm.set_file_status("/test/unique_file.docx", "failed", error_message="err")
        # reset_failed_files is called via the widget's handler
        vm.reset_failed_files(["/test/unique_file.docx"])
        entry = vm.get_file_entry("/test/unique_file.docx")
        assert entry is not None
        assert entry.status == "pending"

    def test_remove_entry_handled_internally(self, vm: BatchListViewModel) -> None:
        _add_synthetic(vm, ["/test/unique_file.docx"])
        assert vm.remove_file("/test/unique_file.docx") is True
        assert vm.entry_count == 0


class TestSummaryRefresh:
    def test_summary_after_add(self, populated_widget: BatchList) -> None:
        assert len(populated_widget.summary_label.text()) > 0

    def test_has_files_property_set(self, populated_widget: BatchList) -> None:
        assert populated_widget.summary_section.property("hasFiles") is True


class TestVisibleReordering:
    def test_move_only_reorders_visible_slots(self, widget, vm):
        paths = ["/test/a.docx", "/test/hidden.docx", "/test/c.docx", "/test/d.docx"]
        _add_synthetic(vm, paths)
        for row in (0, 2, 3):
            vm.set_file_status(paths[row], "completed")
        vm.set_status_filter("completed")
        widget.select_file(paths[3])
        assert not widget._move_current_item_down()
        assert widget._move_current_item(-2)
        assert vm.get_files_for_category("document") == [paths[i] for i in (3, 1, 0, 2)]
        assert not widget._move_current_item_up()
        assert widget.get_current_file() == paths[3]
        assert widget._move_current_item_down()
        assert vm.get_files_for_category("document") == [paths[i] for i in (0, 1, 3, 2)]

    def test_no_selection_returns_false(self, widget):
        assert not widget._move_current_item_down()
        assert not widget._move_current_item_up()


class TestWrapRowLayout:
    def test_create_layout(self, qapp: QApplication) -> None:
        from PySide6.QtWidgets import QWidget

        container = QWidget()
        layout = WrapRowLayout(container, spacing=4)
        assert layout.count() == 0
        assert layout.hasHeightForWidth() is True
        container.deleteLater()

    def test_add_items(self, qapp: QApplication) -> None:
        from PySide6.QtWidgets import QLabel, QWidget

        container = QWidget()
        layout = WrapRowLayout(container, spacing=4)
        for text in ["A", "BB", "CCC"]:
            layout.addWidget(QLabel(text))
        assert layout.count() == 3
        container.deleteLater()


class TestFocus:
    def test_focus_in_event(self, populated_widget: BatchList) -> None:
        from PySide6.QtGui import QFocusEvent

        event = QFocusEvent(QEvent.Type.FocusIn, Qt.FocusReason.TabFocusReason)
        populated_widget.focusInEvent(event)


def test_batch_list_importable() -> None:
    from docwen_gui.widgets.batch_list import BatchList as BL

    assert BL is not None
    from docwen_gui.view_models.batch_list_vm import BatchListViewModel as BLVM

    assert BLVM is not None


@pytest.mark.parametrize("operation", ["move", "sort"])
def test_reorder_retains_inspector_and_focus(qapp, qtbot, operation):
    from PySide6.QtCore import QCoreApplication
    from shiboken6 import isValid

    vm = BatchListViewModel()
    paths = ["/test/c.docx", "/test/a.docx", "/test/b.docx"]
    _add_synthetic(vm, paths)
    widget = BatchList(view_model=vm)
    qtbot.addWidget(widget)
    widget.show()
    vm.activate_tab("document")
    listing = widget._tabs["document"]
    first_card = widget._details
    assert isinstance(first_card, BatchEntryItemWidget)
    assert widget.select_file(paths[0])
    listing.setFocus()
    if operation == "move":
        assert widget._move_current_item_down()
        expected = [paths[1], paths[0], paths[2]]
    else:
        vm.set_sort_state("name", True)
        expected = [paths[1], paths[2], paths[0]]
    QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
    qapp.processEvents()
    QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
    qapp.processEvents()
    assert isValid(first_card)
    assert widget._details is first_card
    assert first_card._entry.file_path == paths[0]
    assert widget.get_current_file() == paths[0]
    assert [listing.model().index(index, 0).data(Qt.ItemDataRole.UserRole) for index in range(3)] == expected
    assert first_card.status_button.text() == str(expected.index(paths[0]) + 1)
    assert listing.hasFocus()
    vm.set_file_status(paths[0], "failed", error_message="reset me")
    assert first_card._entry.status == "failed"
    first_card.reset_button.click()
    retried_entry = vm.get_file_entry(paths[0])
    assert retried_entry is not None and retried_entry.status == "pending"
    vm.set_file_status(paths[0], "completed", output_path="/output/c.md")
    assert first_card._entry.output_path == "/output/c.md"
    first_card.remove_button.click()
    QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
    qapp.processEvents()
    assert vm.get_file_entry(paths[0]) is None
    assert [
        listing.model().index(index, 0).data(Qt.ItemDataRole.UserRole) for index in range(listing.model().rowCount())
    ] == [path for path in expected if path != paths[0]]
