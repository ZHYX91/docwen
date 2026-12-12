"""GUI fixture teardown must honor a window's asynchronous close protocol."""

from __future__ import annotations

import inspect
import sys
from collections.abc import Iterator
from threading import Event

import pytest
from PySide6.QtCore import QCoreApplication, QEvent, QMimeData, QThreadPool, QTimer
from shiboken6 import createdByPython, isValid

from docwen_gui.main_window import MainWindow
from docwen_gui.view_models.main_window_vm import MainWindowViewModel
from docwen_gui.view_models.template_vm import TemplateViewModel

from . import conftest as gui_fixtures

pytestmark = [pytest.mark.gui_smoke, pytest.mark.release_gate]


@pytest.fixture
def blocked_catalog_window(qapp, monkeypatch: pytest.MonkeyPatch) -> Iterator[tuple[MainWindow, Event, Event]]:
    entered = Event()
    release = Event()
    returned = Event()
    read_catalog = TemplateViewModel._read_catalog

    def gated_read(manager, preferred_name):
        entered.set()
        assert release.wait(10), "The test did not release its catalog worker"
        try:
            return read_catalog(manager, preferred_name)
        finally:
            returned.set()

    monkeypatch.setattr(TemplateViewModel, "_read_catalog", staticmethod(gated_read))
    window = MainWindow(view_model=MainWindowViewModel(controller=None))
    try:
        assert entered.wait(3), "The real catalog worker did not start"
        yield window, release, returned
    finally:
        release.set()
        assert QThreadPool.globalInstance().waitForDone(5000), "The test left a catalog worker running"
        qapp.processEvents()
        if isValid(window):
            assert window.close(), "The completed window still rejected closure"
            window.deleteLater()
        QCoreApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
        qapp.processEvents()


def _run_autouse_cleanup() -> None:
    cleanup = inspect.unwrap(gui_fixtures.cleanup_qt_top_level_widgets)()
    next(cleanup)
    try:
        next(cleanup)
    except StopIteration:
        return
    raise AssertionError("The cleanup fixture yielded more than once")


def test_cleanup_waits_for_catalog_before_destroying_its_owner(blocked_catalog_window) -> None:
    window, release, returned = blocked_catalog_window
    completed_at_destruction: list[bool] = []
    window.destroyed.connect(lambda _object=None: completed_at_destruction.append(returned.is_set()))

    assert window._template_vm.busy
    assert not window.close()
    # Releasing the worker requires the GUI event loop to run. The former
    # fixture deleted the owner before processing this queued timer.
    QTimer.singleShot(0, release.set)
    _run_autouse_cleanup()

    assert completed_at_destruction == [True]
    assert not isValid(window)
    assert returned.is_set()


def test_cleanup_deadline_fails_without_destroying_a_busy_owner(blocked_catalog_window, monkeypatch) -> None:
    window, _release, returned = blocked_catalog_window
    shutdown = gui_fixtures.shutdown_main_window

    # Inject only the test helper's budget; keep the actual worker, closeEvent,
    # busy state and teardown path. A timeout must not permit forced deletion.
    monkeypatch.setattr(gui_fixtures, "shutdown_main_window", lambda widget: shutdown(widget, timeout=0.0))
    with pytest.raises(AssertionError):
        _run_autouse_cleanup()

    assert isValid(window)
    assert isValid(window._template_vm)
    assert window._template_vm.busy
    assert not returned.is_set()
    assert not window.close()


@pytest.mark.parametrize("operation", ["catalog", "shutdown"])
def test_window_wait_allows_catalog_worker_to_finish(blocked_catalog_window, qapp, operation) -> None:
    from tests.support.gui import shutdown_main_window, wait_for_template_catalog

    window, release, returned = blocked_catalog_window
    window.show()
    qapp.processEvents()
    # Use the same public refresh entry as ActivationChange without depending
    # on an offscreen platform's window-activation timing. The first worker is
    # still gated; waiting must deliver completion and settle the latest work.
    window._template_vm.refresh_async()
    assert window._template_vm._refresh_operation._pending is not None
    assert not returned.is_set()
    previous_interval = sys.getswitchinterval()
    try:
        # Isolate whether the helper itself allows a Python worker to run,
        # independently of periodic interpreter thread switching.
        sys.setswitchinterval(60.0)
        QTimer.singleShot(0, release.set)
        if operation == "catalog":
            wait_for_template_catalog(window)
        else:
            shutdown_main_window(window)

        assert returned.is_set()
        assert not window._template_vm.busy
        assert isValid(window)
    finally:
        sys.setswitchinterval(previous_interval)
        release.set()
        if isValid(window):
            # A failed wait must not start another refresh during fixture
            # cleanup and obscure the original scheduling failure.
            window._template_vm.cancel_refresh()


def test_cleanup_releases_python_created_clipboard_data(qapp) -> None:
    clipboard = qapp.clipboard()
    payload = QMimeData()
    payload.setText("fixture-owned clipboard payload")
    clipboard.setMimeData(payload)
    try:
        # Qt owns the payload now, but its Python-created binding must not
        # survive into the platform clipboard's native static destructor.
        assert createdByPython(payload)
        _run_autouse_cleanup()
        assert not isValid(payload)
        assert clipboard.text() == ""
    finally:
        clipboard.clear()


def test_cleanup_preserves_native_clipboard_data(qapp) -> None:
    clipboard = qapp.clipboard()
    clipboard.setText("native clipboard payload remains intact")
    payload = clipboard.mimeData()
    assert payload is not None
    try:
        assert not createdByPython(payload)
        _run_autouse_cleanup()
        assert isValid(payload)
        assert clipboard.text() == "native clipboard payload remains intact"
    finally:
        clipboard.clear()
