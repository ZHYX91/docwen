"""Batch selection, virtual rows and the shared inspector use the same input identity."""

from __future__ import annotations

import pytest
from PySide6.QtCore import QItemSelectionModel, QPoint, Qt
from PySide6.QtWidgets import QListView

from docwen_gui.i18n import t
from docwen_gui.view_models.batch_list_vm import BatchListViewModel
from docwen_gui.view_models.main_window_vm import MainWindowViewModel
from docwen_gui.widgets.batch_list import BatchEntryItemWidget, BatchList

from ._batch_list_widget_support import _add_synthetic

pytestmark = pytest.mark.gui


@pytest.fixture
def batch(qtbot):
    vm = BatchListViewModel()
    paths = [f"/projection/p-{number:03d}.md" for number in range(55)]
    widget = BatchList(view_model=vm)
    qtbot.addWidget(widget)
    widget.resize(400, 600)
    widget.show()
    _add_synthetic(vm, paths)
    (listing,) = [
        view for view in widget.findChildren(QListView) if view.isVisible() and view.property("batchCategory")
    ]
    assert listing.property("batchCategory") == "text"
    assert listing.model().rowCount() == len(paths)
    qtbot.waitUntil(lambda: listing.verticalScrollBar().maximum() > 0)
    return widget, listing, vm, paths


def test_status_updates_keep_viewport_and_selection(batch, qtbot):
    widget, listing, vm, paths = batch
    model = listing.model()
    updates = []
    resets = []
    model.dataChanged.connect(lambda start, *_: updates.append(start.row()))
    model.modelReset.connect(lambda: resets.append(True))
    scroll = listing.verticalScrollBar()
    scroll.setValue(scroll.maximum() // 2)
    before = scroll.value()
    for row in (0, 20, 40):
        vm.set_file_status(paths[row], "failed", error_message="retry me", error_count=2)
    assert updates == [0, 20, 40]
    assert not resets
    assert t("components.file_drop.status.failed") in model.index(20).data(Qt.ItemDataRole.AccessibleTextRole)
    assert "retry me" in model.index(20).data(Qt.ItemDataRole.AccessibleDescriptionRole)
    assert scroll.value() == before
    top = QPoint(8, 0)
    anchor = listing.indexAt(top).data(Qt.ItemDataRole.UserRole)
    assert anchor and anchor != paths[0]
    offset = listing.visualRect(listing.indexAt(top)).top()
    vm.remove_file(paths[2])
    qtbot.waitUntil(lambda: listing.indexAt(top).data(Qt.ItemDataRole.UserRole) == anchor)
    assert listing.visualRect(listing.indexAt(top)).top() == offset
    assert widget.get_current_file() == paths[0]
    assert widget.get_selected_files() == [paths[0]]


def test_sort_filter_move_and_delete_share_one_selection(batch, qtbot):
    widget, listing, vm, paths = batch
    assert widget.select_file(paths[3])
    listing.selectionModel().select(listing.model().index(9), QItemSelectionModel.SelectionFlag.Select)
    for index in (3, 5, 9):
        vm.set_file_status(paths[index], "failed", error_message="failure")
    vm.set_sort_state("name", False)
    vm.set_status_filter("failed")
    assert widget.get_selected_files() == [paths[9], paths[3]]
    qtbot.keyClick(listing, Qt.Key.Key_Up, modifier=Qt.KeyboardModifier.ControlModifier)
    assert widget.get_current_file() == paths[3]
    assert widget.get_selected_files() == [paths[9], paths[3]]
    assert listing.currentIndex().row() == 1
    assert vm.get_files_for_category("text")[45:52] == [paths[i] for i in (9, 8, 7, 6, 3, 4, 5)]
    removals = []
    vm.files_removed.connect(removals.append)
    qtbot.keyClick(listing, Qt.Key.Key_Delete)
    assert removals == [[paths[9], paths[3]]]
    assert widget.get_current_file() == paths[5]
    assert widget._details._entry is vm.get_file_entry(paths[5])
    assert listing.model().rowCount() == 1
    assert vm.entry_count == len(paths) - 2
    listing.clearSelection()
    qtbot.keyClick(listing, Qt.Key.Key_Delete)
    assert vm.entry_count == len(paths) - 2
    vm.set_status_filter("all")
    assert widget.get_current_file() == paths[5]


def test_inspector_rebinds_keyboard_actions_and_rejects_detached_buttons(batch, qtbot, qapp):
    widget, listing, vm, paths = batch
    actions = []
    widget.entry_action_requested.connect(lambda action, path: actions.append((action, path)))
    old = widget._details
    assert old.remove_button.isVisible()
    vm.set_file_status(paths[0], "completed", output_path="/output/a.docx")
    qtbot.keyClick(listing, Qt.Key.Key_Return)
    assert actions == [("open_output_location", paths[0])]
    qtbot.keyClick(listing, Qt.Key.Key_Down)
    assert widget._details is old
    assert old.output_row.isHidden()
    assert old.name_label.accessibleName() == "p-001.md"
    vm.set_file_status(paths[1], "failed", error_message="broken input")
    qtbot.keyClick(listing, Qt.Key.Key_Return)
    assert actions[-1] == ("show_error_details", paths[1])
    assert old.reset_button.isVisible()
    vm.clear_files()
    assert not widget.inspector.isVisible()
    assert listing.model().rowCount() == 0
    _add_synthetic(vm, [paths[1]])
    old.remove_button.click()
    assert widget.get_current_file() == paths[1]
    assert widget._details._entry.status == "pending"
    assert widget._details.reset_button.isHidden()
    assert widget._details.output_row.isHidden()
    widget.close()
    qapp.processEvents()
    assert len(widget.findChildren(BatchEntryItemWidget)) == 1


def test_inspector_tracks_input_ownership_across_selection_and_worker_drain(qtbot):
    main = MainWindowViewModel()
    main.set_mode("batch")
    vm = BatchListViewModel(main_vm=main)
    widget = BatchList(view_model=vm)
    qtbot.addWidget(widget)
    paths = ["/projection/a.md", "/projection/b.md"]
    _add_synthetic(vm, paths)
    listing = widget._tabs["text"]
    listing.setCurrentIndex(listing.model().index(0, 0))
    assert widget._details is not None
    button = widget._details.remove_button
    assert button.isEnabled()

    main.reserve_execution_inputs("first", (paths[0],))
    assert not button.isEnabled()
    vm.set_file_status(paths[0], "processing")
    button.click()
    qtbot.keyClick(listing, Qt.Key.Key_Delete)
    assert vm.entry_count == 2
    listing.setCurrentIndex(listing.model().index(1, 0))
    assert button.isEnabled()
    listing.setCurrentIndex(listing.model().index(0, 0))
    assert not button.isEnabled()

    vm.set_file_status(paths[0], "failed", error_message="failed")
    assert widget._details.primary_action_button.isEnabled()
    assert not button.isEnabled()
    main.reserve_execution_inputs("second", (paths[0],))
    main.release_execution_inputs("first")
    assert not button.isEnabled()
    main.release_execution_inputs("second")
    assert button.isEnabled()
    button.click()
    assert vm.get_files() == [paths[1]]


def test_reserved_inputs_block_group_removal_and_one_commit_updates_both_models(qtbot, tmp_path):
    from docwen_core.detection import inspect_file

    main = MainWindowViewModel(file_inspector=inspect_file)
    main.set_mode("batch")
    paths = []
    for i in range(3):
        path = tmp_path / f"input-{i}.md"
        path.write_text("# Sample", encoding="utf-8")
        paths.append(str(path))
    main.add_files(paths)
    vm = BatchListViewModel(main_vm=main)
    vm.add_files(paths)
    widget = BatchList(view_model=vm)
    qtbot.addWidget(widget)
    listing = widget._tabs["text"]
    listing.selectAll()
    main.reserve_execution_inputs("owned", (paths[1],))
    changes = []
    main.files_changed.connect(changes.append)
    widget.remove_selection()
    assert not changes and vm.entry_count == len(main.files) == 3
    main.release_execution_inputs("owned")
    widget.remove_selection()
    assert changes == [[]]
    assert vm.entry_count == 0 and main.files == []
    assert widget.get_current_file() is None


def test_reject_duplicate_or_missing_manual_order_before_mutation(batch):
    _, _, vm, paths = batch
    for malformed in (paths[:-1], [paths[0]] * len(paths), [*paths[:-1], "/other/file.md"]):
        with pytest.raises(ValueError):
            vm.reorder_manual("text", malformed)
        assert vm.get_files_for_category("text") == paths


def test_return_activates_row_and_explicit_conversion_shortcut_stays_global(batch, qtbot, qapp):
    from PySide6.QtGui import QKeySequence, QShortcut

    widget, listing, vm, paths = batch
    vm.set_file_status(paths[0], "completed", output_path="/output/result.docx")
    events = []
    widget.entry_action_requested.connect(lambda key, _path: events.append(key))
    primary = QShortcut(QKeySequence("Return"), widget)
    primary.activated.connect(lambda: events.append("primary"))
    convert = QShortcut(QKeySequence("Ctrl+Return"), widget)
    convert.activated.connect(lambda: events.append("convert"))
    widget.activateWindow()
    listing.setFocus()
    qapp.processEvents()
    qtbot.keyClick(listing, Qt.Key.Key_Return)
    qtbot.keyClick(listing, Qt.Key.Key_Return, modifier=Qt.KeyboardModifier.ControlModifier)
    assert events == ["open_output_location", "convert"]


def test_reset_changes_only_failed_rows_and_keeps_prior_output_on_disk(batch, qtbot, tmp_path):
    widget, listing, vm, paths = batch
    output = tmp_path / "retained.md"
    output.write_text("retained", encoding="utf-8")
    vm.set_file_status(paths[0], "failed", error_message="failed", output_path=str(output), operation_id="old")
    vm.set_file_status(paths[1], "failed", error_message="other")
    vm.set_file_status(paths[2], "completed", output_path=str(output))
    vm.set_status_filter("failed")
    actions = []
    widget.entry_action_requested.connect(lambda action, path: actions.append((action, path)))
    details = widget._details
    assert details.reset_button.text() == t("components.file_drop.batch_list.reset_to_pending")
    qtbot.mouseClick(details.reset_button, Qt.MouseButton.LeftButton)
    entry = vm.get_file_entry(paths[0])
    assert entry.status == "pending" and entry.operation_id is None
    assert not entry.output_paths and not entry.output_path and not entry.error_message
    assert vm.get_file_entry(paths[1]).status == "failed"
    assert vm.get_file_entry(paths[2]).status == "completed"
    assert listing.model().rowCount() == 1 and widget.get_current_file() == paths[1]
    assert actions == []
    assert output.read_text(encoding="utf-8") == "retained"
