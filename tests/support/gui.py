from __future__ import annotations

import time
from typing import Any


def wait_for_template_catalog(window: Any) -> None:
    from PySide6.QtTest import QTest

    deadline = time.monotonic() + 10.0
    while window._template_vm.busy and time.monotonic() < deadline:
        QTest.qWait(5)
    assert not window._template_vm.busy, "Template catalog did not finish loading"


def shutdown_main_window(window: Any, *, timeout: float = 6.0) -> None:
    """Honor asynchronous close before a fixture may delete the window."""
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QApplication
    from shiboken6 import isValid

    if not isValid(window):
        return
    app = QApplication.instance()
    assert app is not None, "MainWindow cleanup requires its QApplication"
    deadline = time.monotonic() + timeout
    accepted = window.close()
    while isValid(window):
        pending = [
            name
            for name, busy in (
                ("execution", window._execution.busy),
                ("inspection", window.view_model.inspection_busy),
                ("paths", window._path_operation.busy),
                ("templates", getattr(getattr(window, "_template_vm", None), "busy", False)),
            )
            if busy
        ]
        if not pending and (accepted or window.close()):
            return
        assert time.monotonic() < deadline, (
            f"MainWindow did not accept close within {timeout:g}s; pending: {', '.join(pending) or 'close rejected'}"
        )
        app.processEvents()
        QTest.qWait(5)
