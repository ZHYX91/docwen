"""Check GUI feedback when the execution presenter receives a policy failure."""

from __future__ import annotations

import pytest

pytestmark = pytest.mark.gui


def test_policy_failure_is_visible_and_associated_with_the_failed_file(main_window, sample_docx) -> None:
    file_path = str(sample_docx)
    request_id = "test-policy-failure"
    message = "SECURITY_CHECK_FAILED: Network access blocked in strict local-only mode"
    main_window._batch_list_vm.add_files([file_path])
    main_window._action_area_vm.show_cancel()

    main_window._results.failed(
        message,
        {"request_id": request_id, "file_path": file_path, "display_name": sample_docx.name},
    )

    info = main_window._info_area_vm
    assert any(
        row.operation_id == request_id and row.message_type == "danger" and "SECURITY_CHECK_FAILED" in row.message
        for row in info.history_rows
    )
    assert info.status_tone == "danger"
    assert info.task_summary.navigate_path == file_path
    assert info.task_summary.failed_count == 1
    assert not main_window._action_area_vm.cancel_visible
    entry = main_window._batch_list_vm.get_file_entry(file_path)
    assert entry is not None
    assert entry.status == "failed" and entry.error_message == message
