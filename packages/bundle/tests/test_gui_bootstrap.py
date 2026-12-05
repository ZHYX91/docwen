"""Tests for bundle/gui_bootstrap.py.

Tests cover argument parsing, control-disable logic, and the bootstrap decision
flow. Real forwarding tests use an isolated application name and IPC directory.
"""

from __future__ import annotations

import os
import threading
import time
from collections.abc import Generator
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

import pytest

from docwen_bundle.gui_bootstrap import (
    ENV_DISABLE_CONTROL,
    ENV_TEST_AUTOCLOSE_MS,
    GUI_FORWARD_TIMEOUT_SECONDS,
    GuiBootstrapDecision,
    bootstrap_gui,
    parse_startup_files,
    should_disable_control,
)

pytestmark = pytest.mark.integration

# ── Fixtures ────────────────────────────────────────────────────────────


@pytest.fixture(autouse=True)
def _clean_env_and_control(monkeypatch: pytest.MonkeyPatch) -> Generator[None, None, None]:
    """Remove IPC-related env vars and reset IPC toggle before each test.

    Both the bootstrap-layer env vars AND the runtime-layer
    ``disable_ipc()`` global must be reset for proper test isolation.
    """
    # The fixture models an ordinary launch; the debugger test overrides this.
    # Mock the observation without stopping the outer coverage tracer.
    monkeypatch.setattr("sys.gettrace", lambda: None)
    for key in (ENV_DISABLE_CONTROL, ENV_TEST_AUTOCLOSE_MS, "DEBUGPY_LAUNCHER_PORT"):
        monkeypatch.delenv(key, raising=False)
    from docwen_runtime.ipc import enable_ipc

    enable_ipc()
    yield
    for key in (ENV_DISABLE_CONTROL, ENV_TEST_AUTOCLOSE_MS, "DEBUGPY_LAUNCHER_PORT"):
        os.environ.pop(key, None)
    enable_ipc()


# ── parse_startup_files tests ───────────────────────────────────────────


class TestParseStartupFiles:
    """Tests for CLI argument parsing."""

    def test_no_args_returns_empty(self) -> None:
        """Just the script name — no files."""
        result = parse_startup_files(["script.py"])
        assert result == []

    def test_empty_argv_returns_empty(self) -> None:
        """Empty argv should return empty list."""
        result = parse_startup_files([])
        assert result == []

    def test_flags_are_skipped(self) -> None:
        """Arguments starting with - are treated as flags."""
        result = parse_startup_files(["script.py", "--help", "-v", "-style", "fusion"])
        assert result == []

    def test_nonexistent_file_is_ignored(self) -> None:
        """Non-existent paths are skipped (logged at debug)."""
        result = parse_startup_files(["script.py", "/nonexistent/path_12345.xyz"])
        assert result == []

    def test_existing_file_is_returned_as_absolute(self) -> None:
        """An existing file should be resolved to an absolute path."""
        # Use the test file itself as an existing file
        test_file = Path(__file__)
        result = parse_startup_files(["script.py", str(test_file)])
        assert len(result) == 1
        assert result[0] == str(test_file.resolve())

    def test_multiple_files(self) -> None:
        """Multiple existing files should all be returned."""
        test_file = Path(__file__)
        result = parse_startup_files(["script.py", str(test_file), str(test_file)])
        assert len(result) == 2

    def test_uses_sys_argv_by_default(self) -> None:
        """Should default to sys.argv when no argv provided."""
        # We can't easily control sys.argv in pytest, but we can verify
        # the function signature works.
        result = parse_startup_files()  # uses sys.argv
        assert isinstance(result, list)


# ── should_disable_control tests ────────────────────────────────────────


class TestShouldDisableControl:
    """Tests for the IPC disable decision logic."""

    def test_default_allows_ipc(self) -> None:
        """By default (no env vars, no debugger), IPC should be enabled."""
        assert not should_disable_control()

    def test_env_var_disables_ipc(self) -> None:
        """DOCWEN_GUI_DISABLE_CONTROL=1 should disable control."""
        os.environ[ENV_DISABLE_CONTROL] = "1"
        assert should_disable_control()

    def test_env_var_truthy_values(self) -> None:
        """Various truthy values should all disable IPC."""
        for val in ("1", "true", "True", "yes", "YES", "on", "ON", "y", "Y"):
            os.environ[ENV_DISABLE_CONTROL] = val
            assert should_disable_control(), f"Value {val!r} should disable control"

    def test_env_var_falsy_values(self) -> None:
        """Falsy values should not disable IPC."""
        for val in ("0", "false", "no", "off", "", "maybe"):
            os.environ[ENV_DISABLE_CONTROL] = val
            assert not should_disable_control(), f"Value {val!r} should not disable control"

    def test_test_autoclose_disables_ipc(self) -> None:
        """Positive DOCWEN_GUI_TEST_AUTOCLOSE_MS should disable IPC."""
        os.environ[ENV_TEST_AUTOCLOSE_MS] = "5000"
        assert should_disable_control()

    def test_test_autoclose_zero_does_not_disable(self) -> None:
        """DOCWEN_GUI_TEST_AUTOCLOSE_MS=0 should not disable IPC."""
        os.environ[ENV_TEST_AUTOCLOSE_MS] = "0"
        assert not should_disable_control()

    def test_debugpy_port_disables_ipc(self) -> None:
        """DEBUGPY_LAUNCHER_PORT should disable IPC."""
        os.environ["DEBUGPY_LAUNCHER_PORT"] = "5678"
        assert should_disable_control()

    @patch("sys.gettrace", return_value=lambda frame: frame)
    def test_debugger_attached_disables_ipc(self, _mock_gettrace) -> None:
        """Active debugger (sys.gettrace() is not None) should disable IPC."""
        # Note: pytest itself has a trace function, so this may already be true.
        # We test the logic directly via the helper.
        assert should_disable_control()


# ── GuiBootstrapDecision tests ─────────────────────────────────────────


class TestGuiBootstrapDecision:
    """Tests for the GUI bootstrap decision."""

    def test_defaults(self) -> None:
        """Default decision should start GUI, not exit."""
        d = GuiBootstrapDecision()
        assert d.should_start_gui is True
        assert d.should_exit is False
        assert d.exit_code == 0
        assert d.files_to_add == []
        assert d.instance_lock is None

    def test_exit_decision(self) -> None:
        """Exit decision with non-zero code."""
        d = GuiBootstrapDecision(should_start_gui=False, should_exit=True, exit_code=42)
        assert d.should_start_gui is False
        assert d.should_exit is True
        assert d.exit_code == 42

    def test_files_passed_to_decision(self) -> None:
        """Files from argv should be in the decision."""
        d = GuiBootstrapDecision(files_to_add=["/a/b.pdf", "/c/d.docx"])
        assert len(d.files_to_add) == 2


# ── bootstrap_gui integration tests ─────────────────────────────────────


@pytest.fixture
def ipc_app_name(monkeypatch: pytest.MonkeyPatch) -> Generator[str, None, None]:
    """Give each live primary/secondary pair its own lock and control endpoint."""
    with TemporaryDirectory(prefix="docwen-bootstrap-") as directory:
        root = Path(directory).resolve()
        if os.name != "nt":
            monkeypatch.setenv("XDG_RUNTIME_DIR", str(root))
        yield root.name


class TestBootstrapGui:
    """Integration tests for the bootstrap_gui function."""

    @pytest.mark.parametrize("delay_phase", ["primary_startup", "response"])
    def test_secondary_file_waits_for_slow_primary_without_duplicate_delivery(
        self, delay_phase: str, ipc_app_name: str
    ) -> None:
        from docwen_runtime.control import ControlServer

        test_file = str(Path(__file__).resolve())
        received: list[str] = []
        primary = bootstrap_gui(ipc_app_name, argv=["script.py"])

        def handle(action: str, payload: dict[str, object]) -> dict[str, bool]:
            assert action == "open"
            if delay_phase == "response":
                time.sleep(1.2)
            received.append(str(payload["file"]))
            return {"accepted": True}

        server = ControlServer(handle, app_name=ipc_app_name)
        delayed_start = threading.Timer(5.5 if delay_phase == "primary_startup" else 0, server.start)
        delayed_start.start()
        try:
            secondary = bootstrap_gui(ipc_app_name, argv=["script.py", test_file])
            assert secondary.should_exit and not secondary.should_start_gui
            assert secondary.exit_code == 0
            assert received == [test_file]
        finally:
            delayed_start.join(timeout=10)
            server.stop()
            if primary.instance_lock:
                primary.instance_lock.release()

    def test_forward_attempt_never_exceeds_outer_deadline(self, monkeypatch: pytest.MonkeyPatch) -> None:
        from docwen_bundle import gui_bootstrap

        calls: list[tuple[str, dict[str, object], float]] = []

        class _Client:
            def request(self, action: str, payload: dict[str, object], *, timeout: float) -> None:
                calls.append((action, payload, timeout))

        clock = iter((100.9,))
        monkeypatch.setattr(gui_bootstrap.time, "monotonic", lambda: next(clock))

        gui_bootstrap._send_when_control_ready(
            _Client(),
            "activate",
            {},
            deadline=101.0,
        )

        assert len(calls) == 1
        action, payload, timeout = calls[0]
        assert action == "activate"
        assert payload == {"_deadline_monotonic": 101.0}
        assert timeout == pytest.approx(0.1)

    @pytest.mark.parametrize("with_files", [False, True])
    def test_secondary_preserves_full_deadline_at_coarse_clock_tick(
        self, with_files: bool, ipc_app_name: str, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        from docwen_bundle import gui_bootstrap
        from docwen_runtime.control import ControlClient

        # The Windows CI clock produced this value. Subtracting it from
        # (started_at + 30.0) rounds above 30.0 even though the deadline is exact.
        started_at = 503.046
        now = started_at
        received: list[tuple[str, dict[str, object]]] = []

        def request(_client: ControlClient, action: str, payload: dict[str, object], *, timeout: float) -> None:
            nonlocal now
            assert timeout > 0
            received.append((action, payload))
            now += 0.5

        monkeypatch.setattr(gui_bootstrap, "time", SimpleNamespace(monotonic=lambda: now))
        monkeypatch.setattr(ControlClient, "request", request)
        files: list[str] = []
        if with_files:
            extra_file = tmp_path / "second.md"
            extra_file.write_text("# Second file", encoding="utf-8")
            files = [str(Path(__file__).resolve()), str(extra_file.resolve())]
        primary = bootstrap_gui(ipc_app_name, argv=["script.py"])
        try:
            secondary = bootstrap_gui(ipc_app_name, argv=["script.py", *files])
            assert secondary.should_exit and not secondary.should_start_gui
            assert secondary.exit_code == 0
            assert secondary.instance_lock is None
            # Keep the existing 30-second contract independent of the
            # implementation constant so extending its budget fails here.
            expected_deadline = 533.046
            expected = (
                [("open", {"file": file, "_deadline_monotonic": expected_deadline}) for file in files]
                if files
                else [("activate", {"_deadline_monotonic": expected_deadline})]
            )
            assert received == expected
        finally:
            if primary.instance_lock:
                primary.instance_lock.release()

    def test_bootstrap_with_ipc_disabled(self) -> None:
        """When IPC is disabled, bootstrap should return start_gui=True."""
        os.environ[ENV_DISABLE_CONTROL] = "1"
        decision = bootstrap_gui("test_bootstrap_disabled")
        assert decision.should_start_gui is True
        assert decision.should_exit is False
        assert decision.instance_lock is None

    def test_bootstrap_primary_instance(self, ipc_app_name: str) -> None:
        """First bootstrap should acquire lock and return start_gui=True."""
        decision = bootstrap_gui(ipc_app_name)
        try:
            assert decision.should_start_gui is True
            assert decision.should_exit is False
            assert decision.instance_lock is not None
        finally:
            if decision.instance_lock:
                decision.instance_lock.release()

    def test_bootstrap_secondary_instance_forwards(self, ipc_app_name: str) -> None:
        """Second bootstrap activates the primary through runtime/control."""
        from docwen_runtime.control import ControlServer

        received: list[tuple[str, dict[str, object]]] = []
        decision1 = bootstrap_gui(ipc_app_name, argv=["script.py"])
        server = ControlServer(
            lambda action, payload: received.append((action, payload)) or {"accepted": True},
            app_name=ipc_app_name,
        )
        server.start()
        try:
            assert decision1.should_start_gui is True
            started_at = time.monotonic()
            decision2 = bootstrap_gui(ipc_app_name, argv=["script.py"])
            completed_at = time.monotonic()
            assert decision2.should_start_gui is False
            assert decision2.should_exit is True
            assert decision2.exit_code == 0
            assert decision2.instance_lock is None
            assert len(received) == 1
            action, payload = received[0]
            assert action == "activate"
            deadline = payload.get("_deadline_monotonic")
            assert isinstance(deadline, float)
            assert completed_at < deadline
            assert started_at + GUI_FORWARD_TIMEOUT_SECONDS <= deadline <= completed_at + GUI_FORWARD_TIMEOUT_SECONDS
        finally:
            server.stop()
            if decision1.instance_lock:
                decision1.instance_lock.release()

    def test_bootstrap_secondary_with_files(self, ipc_app_name: str) -> None:
        """Secondary instance forwards canonical files through runtime/control."""
        from docwen_runtime.control import ControlServer

        test_file = str(Path(__file__).resolve())
        received: list[tuple[str, dict[str, object]]] = []
        decision1 = bootstrap_gui(ipc_app_name, argv=["script.py"])
        server = ControlServer(
            lambda action, payload: received.append((action, payload)) or {"accepted": True},
            app_name=ipc_app_name,
        )
        server.start()
        try:
            assert decision1.should_start_gui is True
            started_at = time.monotonic()
            decision2 = bootstrap_gui(
                ipc_app_name,
                argv=["script.py", test_file],
            )
            completed_at = time.monotonic()
            assert decision2.should_start_gui is False
            assert decision2.should_exit is True
            assert decision2.exit_code == 0
            assert len(received) == 1
            action, payload = received[0]
            assert action == "open"
            assert payload.get("file") == test_file
            deadline = payload.get("_deadline_monotonic")
            assert isinstance(deadline, float)
            assert completed_at < deadline
            assert started_at + GUI_FORWARD_TIMEOUT_SECONDS <= deadline <= completed_at + GUI_FORWARD_TIMEOUT_SECONDS
        finally:
            server.stop()
            if decision1.instance_lock:
                decision1.instance_lock.release()
