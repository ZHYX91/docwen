"""Current GUI smoke-test support for critical widgets and interactions.

Uses pytest-qt (qtbot) against the real MainWindow, dialogs, and components.
Marked as ``pytest.mark.gui`` so tests can be excluded from fast CI runs.

Tests cover:
- MainWindow widget hierarchy via objectName lookups
- AboutDialog creation and content labels
- SettingsDialog creation and tab navigation
- FeedbackHelper error/warn/info/confirm message boxes
- Centralized QAction existence and keyboard shortcut bindings
- TemplateSelector list population and selection
- NumberingAddDialog basic creation
- Screenshot capture (best-effort, skipped silently when unavailable)
"""

from __future__ import annotations

import contextlib
import os
from pathlib import Path
from unittest.mock import patch

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

pytestmark = pytest.mark.gui


def _save_screenshot(widget, name: str, screenshot_dir: Path) -> str | None:
    """Capture a widget screenshot below pytest's temporary root."""
    try:
        pixmap = widget.grab()
        path = screenshot_dir / f"{name}.png"
        screenshot_dir.mkdir(parents=True, exist_ok=True)
        pixmap.save(str(path), "PNG")
        return str(path)
    except Exception:
        return None


@pytest.fixture
def window(qtbot, qapp):
    """Return an exposed MainWindow with a null controller."""
    from tests.support.gui import shutdown_main_window, wait_for_template_catalog

    from docwen_gui.main_window import MainWindow
    from docwen_gui.view_models.main_window_vm import MainWindowViewModel

    vm = MainWindowViewModel(controller=None)
    w = MainWindow(view_model=vm)
    w.setup_ui()
    qtbot.addWidget(w, before_close_func=shutdown_main_window)
    with qtbot.waitExposed(w):
        w.show()
    wait_for_template_catalog(w)
    return w


__all__ = (
    "Path",
    "_save_screenshot",
    "contextlib",
    "patch",
    "pytestmark",
    "window",
)
