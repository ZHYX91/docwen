from __future__ import annotations

import errno
import json
import os
import stat
from pathlib import Path

import pytest
from tools import qa, workspace_cleanup, workspace_root

pytestmark = pytest.mark.unit


@pytest.fixture(autouse=True)
def isolate_runtime_from_architecture_checks(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(qa.source_checks, "architecture_steps", list)


def _governance_root(engineering_root: Path) -> Path:
    governed = engineering_root / ".workspace"
    governed.mkdir(parents=True)
    (governed / "README.md").write_text("# DocWen 本地工作区\n", encoding="utf-8")
    for name in workspace_root._GOVERNANCE_DIRECTORIES:
        (governed / name).mkdir()
    return governed


@pytest.mark.parametrize("failure", [None, "pytest", "source-manifest", "gui", "missing-report"])
def test_full_coverage_exports_one_report_set_and_cleans_only_successful_raw_runs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str], failure: str | None
) -> None:
    governed = _governance_root(tmp_path / "engineering")
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(governed))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_should_use_short_runtime_drive", lambda **_kwargs: False)
    commands = []
    observed = []

    def run(command, *, env=None):
        commands.append(command)
        if "pytest" in command:
            root = Path(env[qa.PYTEST_RUNTIME_ROOT_ENV])
            observed.append(root)
            assert Path(env["COVERAGE_FILE"]).parent == root
            assert env["DOCWEN_TEST_ALLOW_COVERAGE_TRACE"] == "1"
            assert "--cov-fail-under=81" in command
            assert "--cov" in command
            assert "tests._pytest_hooks.progress" in command
            assert not any(arg.startswith("--cov=docwen_gui") for arg in command)
            for name in qa.qa_reports.VISIBILITY_REPORTS:
                if failure != "missing-report" or name != "skip_report.json":
                    (root / "reports" / name).write_text("{}", encoding="utf-8")
            (root / "coverage.xml").write_text("<coverage/>", encoding="utf-8")
            (root / "private-test-fixture.env").write_text("not an exported report", encoding="utf-8")
            return 7 if failure == "pytest" else 0
        if failure == "source-manifest" and "tools/check_coverage_source_manifest.py" in command:
            return 8
        if failure == "gui" and "tools/check_gui_coverage.py" in command:
            return 9
        return 0

    monkeypatch.setattr(qa, "_run", run)
    report = governed / "acceptance" / "qa-reports"
    result = qa.main(["--tests-only", "--suite", "full", "--coverage", "--report-output", str(report)])
    assert (result == 0) is (failure is None)
    output = capsys.readouterr().out
    for name in ("pytest process", "coverage gates", "report export"):
        assert f"[qa] {name} elapsed:" in output
    assert ("[qa] raw runtime cleanup elapsed:" in output) is (failure is None)
    assert len(observed) == 1
    assert len(commands) == 4  # One test run and three summaries from its single XML.
    assert not (report / "private-test-fixture.env").exists()
    assert observed[0].exists() is (failure is not None)
    if failure != "missing-report":
        summary = json.loads((report / "summary.json").read_text(encoding="utf-8"))
        assert summary["exitCode"] == result
        assert set(summary["reports"]) == {*qa.qa_reports.VISIBILITY_REPORTS, "coverage.xml"}


def test_coverage_cannot_claim_the_full_product_from_a_fast_selection() -> None:
    with pytest.raises(SystemExit) as error:
        qa.main(["--coverage", "--suite", "fast"])
    assert error.value.code == 2


def test_platform_selection_unions_fast_and_release_cases_with_platform_exclusions(monkeypatch) -> None:
    monkeypatch.setattr(qa.sys, "platform", "linux")
    expression = qa._platform_mark_expr(f"(({qa.FAST_MARK_EXPR}) or ({qa.RELEASE_GATE_MARK_EXPR}))")
    assert (
        expression
        == "(((unit or contract) and not slow) or (release_gate and (integration or gui_smoke or e2e))) and not windows_only and not macos_only"
    )


def test_full_qa_uses_the_explicit_pytest_runtime_root(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    commands: list[list[str]] = []
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    environments: list[dict[str, str] | None] = []

    def _record_command(command: list[str], *, env: dict[str, str] | None = None) -> int:
        commands.append(command)
        environments.append(env)
        return 0

    monkeypatch.setattr(qa, "_run", _record_command)
    workspace = _governance_root(tmp_path / "engineering")
    pytest_temp = workspace / "temp" / "docwen" / "pytest" / "isolated-pytest-temp"
    short_view = Path("W:\\")
    mounted: list[Path] = []
    unmounted: list[tuple[str, Path]] = []
    monkeypatch.setattr(qa, "_should_use_short_runtime_drive", lambda *, suite: suite == "full")
    monkeypatch.setattr(qa, "mount_short_drive", lambda root: mounted.append(root) or "W:")
    monkeypatch.setattr(qa, "drive_root", lambda _drive: short_view)
    monkeypatch.setattr(
        qa,
        "unmount_short_drive",
        lambda drive, *, expected_target: unmounted.append((drive, expected_target)),
    )

    assert (
        qa.main(
            [
                "--suite",
                "full",
                "--skip-ruff",
                "--skip-pyright",
                "--pytest-runtime-root",
                str(pytest_temp),
                "--workspace-root",
                str(workspace),
            ]
        )
        == 0
    )
    assert len(commands) == 1
    runtime_root = pytest_temp.resolve()
    assert commands[0][-4:] == [
        "--basetemp",
        str(short_view / qa.PYTEST_BASETEMP_NAME),
        "-o",
        f"cache_dir={short_view / qa.PYTEST_CACHE_NAME}",
    ]
    assert environments[0] is not None
    assert environments[0]["DOCWEN_PYTEST_RUNTIME_ROOT"] == str(short_view)
    assert environments[0]["DOCWEN_PYTEST_REPORT_DIR"] == str(short_view / qa.PYTEST_REPORT_NAME)
    assert environments[0][qa.WORKSPACE_ROOT_ENV] == str(workspace)
    assert environments[0]["DOCWEN_RUNTIME_ROOT"] == str(runtime_root / "r")
    assert mounted == [runtime_root]
    assert unmounted == [("W:", runtime_root)]


def test_qa_discovers_default_runtime_above_repos(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    engineering_root = tmp_path / "DocWen-Workspace"
    repo = engineering_root / "repos" / "docwen"
    repo.mkdir(parents=True)
    governed = _governance_root(engineering_root)
    monkeypatch.delenv(qa.WORKSPACE_ROOT_ENV, raising=False)

    assert qa._default_pytest_parent(repo) == governed / "temp"


def test_qa_rejects_repository_internal_pytest_runtime_root(tmp_path: Path) -> None:
    repo_root = tmp_path / "repo"
    repo_root.mkdir()
    requested_root = repo_root / ".pytest-runtime"

    with pytest.raises(ValueError, match="must be outside the repository"):
        qa._pytest_runtime_environment(repo_root.resolve(), requested_root)

    assert not requested_root.exists()


def test_qa_builds_one_workspace_contained_pytest_runtime_environment(tmp_path: Path) -> None:
    repo_root = tmp_path / "repo"
    repo_root.mkdir()
    workspace = _governance_root(tmp_path / "engineering")
    requested_root = workspace / "temp" / "docwen" / "pytest" / "caller-runtime"

    runtime_root, environment, owned = qa._pytest_runtime_environment(
        repo_root.resolve(),
        requested_root,
        workspace_root=workspace,
    )

    assert runtime_root == requested_root.resolve()
    assert environment["DOCWEN_PYTEST_RUNTIME_ROOT"] == str(runtime_root)
    assert environment["DOCWEN_PYTEST_REPORT_DIR"] == str(runtime_root / qa.PYTEST_REPORT_NAME)
    assert environment[qa.WORKSPACE_ROOT_ENV] == str(workspace)
    assert environment["TEMP"] == str(runtime_root / qa.PYTEST_SYSTEM_TEMP_NAME)
    assert environment["TMP"] == str(runtime_root / qa.PYTEST_SYSTEM_TEMP_NAME)
    assert environment["TMPDIR"] == str(runtime_root / qa.PYTEST_SYSTEM_TEMP_NAME)
    assert environment["DOCWEN_PYTEST_MAX_MISSING_PRIMARY_MARKERS"] == str(qa.PYTEST_PRIMARY_MARKER_DEBT_LIMIT)
    assert all(
        (runtime_root / name).is_dir()
        for name in (
            qa.PYTEST_BASETEMP_NAME,
            qa.PYTEST_CACHE_NAME,
            qa.PYTEST_REPORT_NAME,
            qa.PYTEST_SYSTEM_TEMP_NAME,
        )
    )
    assert owned is False


def test_qa_rejects_a_local_runtime_outside_the_governed_workspace(tmp_path: Path) -> None:
    repo_root = tmp_path / "repo"
    repo_root.mkdir()
    workspace = _governance_root(tmp_path / "engineering")
    external = tmp_path / "drive-root-style-runtime"

    with pytest.raises(ValueError, match="must stay inside the governed workspace temp tree"):
        qa._pytest_runtime_environment(
            repo_root.resolve(),
            external,
            workspace_root=workspace,
        )

    assert not external.exists()


def test_qa_owns_and_removes_its_default_runtime_after_success(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    governed_workspace = _governance_root(tmp_path / "engineering")
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(governed_workspace))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    observed: list[Path] = []

    def _successful_run(_command: list[str], *, env: dict[str, str] | None = None) -> int:
        assert env is not None
        observed.append(Path(env[qa.PYTEST_RUNTIME_ROOT_ENV]))
        assert (observed[-1] / qa.PYTEST_RUNTIME_LEASE).is_file()
        return 0

    monkeypatch.setattr(qa, "_run", _successful_run)
    assert qa.main(["--skip-ruff", "--skip-pyright"]) == 0
    assert len(observed) == 1
    assert not observed[0].exists()


def test_qa_retains_owned_runtime_on_failure(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    governed_workspace = _governance_root(tmp_path / "engineering")
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(governed_workspace))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    observed: list[Path] = []

    def _failed_run(_command: list[str], *, env: dict[str, str] | None = None) -> int:
        assert env is not None
        observed.append(Path(env[qa.PYTEST_RUNTIME_ROOT_ENV]))
        return 7

    monkeypatch.setattr(qa, "_run", _failed_run)
    assert qa.main(["--skip-ruff", "--skip-pyright"]) == 7
    lease = json.loads((observed[0] / qa.PYTEST_RUNTIME_LEASE).read_text(encoding="utf-8"))
    assert lease["state"] == "retained-failure"


def test_qa_marks_owned_runtime_when_success_cleanup_fails(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    governed_workspace = _governance_root(tmp_path / "engineering")
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(governed_workspace))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    monkeypatch.setattr(qa, "_run", lambda _command, *, env=None: 0)
    observed: list[Path] = []

    def fail_cleanup(runtime_root: Path) -> None:
        observed.append(runtime_root)
        raise OSError("locked")

    monkeypatch.setattr(qa, "_cleanup_owned_runtime", fail_cleanup)

    assert qa.main(["--skip-ruff", "--skip-pyright"]) == 2
    assert len(observed) == 1
    lease = json.loads((observed[0] / qa.PYTEST_RUNTIME_LEASE).read_text(encoding="utf-8"))
    assert lease["state"] == "retained-cleanup-failure"
    assert lease["cleanupError"] == "OSError:locked"


@pytest.mark.parametrize("fault", ["marker-removed", "record", "foreign-marker", "foreign-root", "recovery"])
def test_qa_partial_cleanup_keeps_primary_failure_and_known_identity(tmp_path, monkeypatch, capsys, fault):
    governed = _governance_root(tmp_path / "engineering")
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(governed))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    monkeypatch.setattr(qa, "_run", lambda _command, *, env=None: 0)
    observed = []
    snapshots = []
    original_open = Path.open

    def cleanup(root):
        observed.append(root)
        marker = root / qa.PYTEST_RUNTIME_LEASE
        snapshots.append((json.loads(marker.read_text()), root.stat().st_ino))
        (root / "remaining-sample").write_bytes(b"original evidence")
        marker.unlink()
        if fault == "foreign-marker":
            marker.write_bytes(b'{"owner":"foreign"}')
        elif fault == "foreign-root":
            root.rename(root.with_name(root.name + "-original"))
            root.mkdir()
            (root / "foreign").write_bytes(b"untouched")
        elif fault in {"record", "recovery"}:

            def fail_record(self, mode="r", *args, **kwargs):
                if mode == "x" and (
                    self.name == qa.PYTEST_RUNTIME_LEASE
                    or (fault == "recovery" and self.name.endswith(".recovery.json"))
                ):
                    raise OSError("recording unavailable: " + self.name)
                return original_open(self, mode, *args, **kwargs)

            monkeypatch.setattr(Path, "open", fail_record)
        raise OSError(errno.ENOTEMPTY, "injected partial cleanup", str(root))

    monkeypatch.setattr(qa, "_cleanup_owned_runtime", cleanup)
    assert qa.main(["--skip-ruff", "--skip-pyright"]) == 2
    [root] = observed  # No second recursive deletion attempt.
    [(before, inode)] = snapshots
    error = capsys.readouterr().err
    assert "injected partial cleanup" in error and "pytest runtime cleanup failed" in error
    recovery = root.with_name(root.name + ".recovery.json")
    if fault == "marker-removed":
        after = json.loads((root / qa.PYTEST_RUNTIME_LEASE).read_text())
        assert after["state"] == "retained-cleanup-failure"
        assert after["outcome"] == "completed-success"
        assert {key: after[key] for key in ("pid", "createdAt", "finishedAt", "root", "owner")} == {
            key: before[key] for key in ("pid", "createdAt", "finishedAt", "root", "owner")
        }
        assert "injected partial cleanup" in after["cleanupError"]
        assert (root / "remaining-sample").read_bytes() == b"original evidence"
        assert not recovery.exists()
    elif fault == "recovery":
        assert "recording unavailable" in error
        assert not recovery.exists()
        assert not (root / qa.PYTEST_RUNTIME_LEASE).exists()
    else:
        record = json.loads(recovery.read_text())
        assert record["knownOutcome"] == "completed-success"
        assert record["rootIdentity"]["inode"] == inode
        assert record["lease"]["createdAt"] == before["createdAt"]
        assert "injected partial cleanup" in record["error"]
        assert record["phase"] == "cleanup-recording"
        if fault == "foreign-marker":
            assert (root / qa.PYTEST_RUNTIME_LEASE).read_bytes() == b'{"owner":"foreign"}'
        if fault == "foreign-root":
            assert (root / "foreign").read_bytes() == b"untouched"
            assert not (root / qa.PYTEST_RUNTIME_LEASE).exists()


def test_qa_can_own_and_remove_a_new_explicit_short_root(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    workspace = _governance_root(tmp_path / "engineering")
    runtime_root = workspace / "temp" / "docwen" / "pytest" / "short"
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    monkeypatch.setattr(qa, "_run", lambda _command, *, env=None: 0)

    assert (
        qa.main(
            [
                "--skip-ruff",
                "--skip-pyright",
                "--pytest-runtime-root",
                str(runtime_root),
                "--own-pytest-runtime",
                "--workspace-root",
                str(workspace),
            ]
        )
        == 0
    )
    assert not runtime_root.exists()


def test_qa_marks_an_interrupted_owned_runtime_and_keeps_it_inside_workspace(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    workspace = _governance_root(tmp_path / "engineering")
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(workspace))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    monkeypatch.setattr(qa, "_should_use_short_runtime_drive", lambda *, suite: False)

    def _interrupt(_command: list[str], *, env: dict[str, str] | None = None) -> int:
        raise KeyboardInterrupt

    monkeypatch.setattr(qa, "_run", _interrupt)

    assert qa.main(["--skip-ruff", "--skip-pyright"]) == 130
    runtimes = list((workspace / "temp").glob(f"{qa.PYTEST_RUNTIME_PREFIX}*"))
    assert len(runtimes) == 1
    lease = json.loads((runtimes[0] / qa.PYTEST_RUNTIME_LEASE).read_text(encoding="utf-8"))
    assert lease["state"] == "retained-interrupted"


def test_qa_start_does_not_scan_or_remove_other_runs(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    workspace = _governance_root(tmp_path / "engineering")
    expired = workspace / "temp" / "docwen" / "pytest" / "expired"
    expired.mkdir(parents=True)
    (expired / qa.PYTEST_RUNTIME_LEASE).write_text(
        json.dumps(
            {
                "schemaVersion": 1,
                "owner": "docwen.tools.qa",
                "kind": "pytest-runtime",
                "pid": 999_999_999,
                "createdAt": "2020-01-01T00:00:00Z",
                "state": "retained-interrupted",
                "root": str(expired.resolve()),
            }
        ),
        encoding="utf-8",
    )
    marker = expired / qa.PYTEST_RUNTIME_LEASE
    before = marker.read_bytes()
    plan = workspace_cleanup.create_plan(workspace_root=workspace)
    assert [Path(entry["path"]) for entry in plan["entries"]] == [expired]
    monkeypatch.setattr(workspace_cleanup, "create_plan", lambda **_: pytest.fail("unrelated run scan"))
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(workspace))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    monkeypatch.setattr(qa, "_run", lambda _command, *, env=None: 0)

    assert qa.main(["--skip-ruff", "--skip-pyright"]) == 0
    assert marker.read_bytes() == before


def test_qa_refuses_to_own_a_preexisting_explicit_root(tmp_path: Path) -> None:
    runtime_root = tmp_path / "preexisting"
    runtime_root.mkdir()

    with pytest.raises(ValueError, match="must not already exist"):
        qa._pytest_runtime_environment(
            tmp_path / "repo",
            runtime_root,
            own_requested_root=True,
        )


def test_qa_passes_its_current_interpreter_to_pyright(monkeypatch: pytest.MonkeyPatch) -> None:
    commands: list[list[str]] = []
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    monkeypatch.setattr(qa, "_run", lambda command, *, env=None: commands.append(command) or 0)

    assert qa.main(["--skip-ruff", "--skip-pytest"]) == 0
    assert commands == [command for _, command, _ in qa.source_checks.typecheck_steps()]


def test_xdist_auto_is_bounded_but_an_explicit_worker_count_is_exact(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv(qa.PYTEST_XDIST_ENV, raising=False)
    monkeypatch.setattr(qa.importlib.util, "find_spec", lambda _name: object())
    monkeypatch.delenv(qa.PYTEST_XDIST_WORKERS_ENV, raising=False)
    monkeypatch.delenv(qa.PYTEST_XDIST_MAX_PROCESSES_ENV, raising=False)

    assert qa._xdist_args() == [
        "-n",
        "auto",
        "--dist",
        "loadfile",
        "--maxprocesses",
        qa.PYTEST_XDIST_DEFAULT_MAX_PROCESSES,
    ]

    monkeypatch.setenv(qa.PYTEST_XDIST_WORKERS_ENV, "3")
    assert qa._xdist_args() == ["-n", "3", "--dist", "loadfile"]


def test_xdist_can_be_disabled_explicitly(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(qa.PYTEST_XDIST_ENV, "0")

    assert qa._xdist_args() == []


def test_xdist_auto_rejects_an_invalid_process_cap(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(qa.PYTEST_XDIST_ENV, "1")
    monkeypatch.setattr(qa.importlib.util, "find_spec", lambda _name: object())
    monkeypatch.setenv(qa.PYTEST_XDIST_WORKERS_ENV, "auto")
    monkeypatch.setenv(qa.PYTEST_XDIST_MAX_PROCESSES_ENV, "0")

    with pytest.raises(ValueError, match=qa.PYTEST_XDIST_MAX_PROCESSES_ENV):
        qa._xdist_args()


def test_qa_rejects_linked_pytest_runtime_root(tmp_path: Path) -> None:
    repo_root = tmp_path / "repo"
    repo_root.mkdir()
    target = tmp_path / "target"
    target.mkdir()
    linked_root = tmp_path / "linked-runtime"
    try:
        linked_root.symlink_to(target, target_is_directory=True)
    except OSError as error:
        pytest.skip(f"directory symlink unavailable: {error}")

    with pytest.raises(ValueError, match="must not traverse a link or reparse point"):
        qa._pytest_runtime_environment(repo_root.resolve(), linked_root)


def test_owned_runtime_cleanup_handles_a_windows_extended_length_tree(tmp_path: Path) -> None:
    runtime_root = tmp_path / "owned-runtime"
    runtime_root.mkdir()
    qa._write_runtime_lease(runtime_root, state="active")
    deep = runtime_root
    while len(str(deep)) < 300:
        deep /= "long-path-segment"
    os.makedirs(qa._windows_extended_path(deep))

    qa._cleanup_owned_runtime(runtime_root)

    assert not runtime_root.exists()


def test_owned_runtime_cleanup_clears_a_readonly_file_attribute(tmp_path: Path) -> None:
    runtime_root = tmp_path / "owned-runtime"
    runtime_root.mkdir()
    qa._write_runtime_lease(runtime_root, state="active")
    payload = runtime_root / "readonly.bin"
    payload.write_bytes(b"owned")
    payload.chmod(stat.S_IREAD)

    qa._cleanup_owned_runtime(runtime_root)

    assert not runtime_root.exists()


def test_qa_platform_mark_expressions_exclude_linux_tests_off_linux(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(qa.sys, "platform", "win32")

    assert "not linux_only" in qa._platform_fast_mark_expr()
    assert "not linux_only" in qa._platform_release_mark_expr()

    monkeypatch.setattr(qa.sys, "platform", "linux")
    assert "not linux_only" not in qa._platform_fast_mark_expr()
    assert "not linux_only" not in qa._platform_release_mark_expr()


def test_qa_root_pin_failure_preserves_external_hold_before_any_recursive_cleanup(tmp_path, monkeypatch, capsys):
    from tools import run_lease, workspace_cleanup

    governed = _governance_root(tmp_path / "engineering")
    monkeypatch.setenv(qa.WORKSPACE_ROOT_ENV, str(governed))
    monkeypatch.delenv(qa.PYTEST_RUNTIME_ROOT_ENV, raising=False)
    monkeypatch.setattr(qa, "_scan_private_symbol_usage", lambda _repo: 0)
    monkeypatch.setattr(qa, "_run", lambda _command, *, env=None: 0)
    observations = []

    class UnavailablePin:
        def __init__(self, lease):
            self.lease = lease

        def __enter__(self):
            marker = self.lease.marker
            (self.lease.root / "original-evidence").write_bytes(b"keep this failure evidence")
            observations.append((self.lease.root, marker.read_bytes()))
            raise OSError("directory object pin unavailable")

        def __exit__(self, *args):
            raise AssertionError("an unacquired pin must not exit")

    def forbidden_cleanup(_root):
        raise AssertionError("recursive cleanup must not run without root identity pin")

    monkeypatch.setattr(run_lease.OwnedRunLease, "pin_root", lambda lease: UnavailablePin(lease))
    monkeypatch.setattr(qa, "_cleanup_owned_runtime", forbidden_cleanup)
    assert qa.main(["--skip-ruff", "--skip-pyright"]) == 2
    [(runtime, marker_before)] = observations
    assert (runtime / qa.PYTEST_RUNTIME_LEASE).read_bytes() == marker_before
    assert (runtime / "original-evidence").read_bytes() == b"keep this failure evidence"
    record = json.loads(runtime.with_name(runtime.name + ".recovery.json").read_text())
    assert record["phase"] == "cleanup-identity"
    assert record["knownOutcome"] == "completed-success"
    assert record["lease"]["state"] == "completed-success"
    assert "directory object pin unavailable" in record["error"]
    assert "pytest runtime cleanup failed" in capsys.readouterr().err
    with pytest.raises(ValueError, match="pending_run_recovery"):
        workspace_cleanup._assert_no_pending_run_recovery(runtime)


def test_qa_subprocess_environment_preserves_owned_runtime_and_caller_environment(tmp_path, monkeypatch):
    from types import SimpleNamespace

    repo = tmp_path / "current"
    source = repo / "packages/apps/cli/src"
    source.mkdir(parents=True)
    monkeypatch.setattr(qa, "__file__", str(repo / "tools/qa.py"))
    supplied = {
        "PYTHONPATH": "previous-checkout",
        "TEMP": "owned-temp",
        "DOCWEN_RUNTIME_ROOT": "owned-runtime",
        "COVERAGE_FILE": "owned-coverage",
        "DOCWEN_PYTEST_REPORT_DIR": "owned-reports",
    }
    before = dict(supplied)
    observed = []
    monkeypatch.setattr(
        qa.subprocess, "run", lambda *args, **kwargs: observed.append(kwargs) or SimpleNamespace(returncode=0)
    )
    assert qa._run(["python", "-V"], env=supplied) == 0
    env = observed[0]["env"]
    assert env["PYTHONPATH"].split(os.pathsep) == [str(source), "previous-checkout"]
    assert {key: env[key] for key in before if key != "PYTHONPATH"} == {
        key: value for key, value in before.items() if key != "PYTHONPATH"
    }
    assert supplied == before


@pytest.mark.parametrize("entry", ["qa", "source"])
def test_new_interpreter_imports_current_checkout_before_another_checkout(tmp_path, monkeypatch, entry):
    import sys

    from tools import run_source

    current, other = tmp_path / "current", tmp_path / "other"
    names = {"apps/cli": "checkout_cli_probe", "plugins/optimizers/gongwen": "checkout_optimizer_probe"}
    expected = []
    old_sources = []
    for checkout in (current, other):
        for package, name in names.items():
            source = checkout / "packages" / package / "src"
            module = source / name / "__init__.py"
            module.parent.mkdir(parents=True)
            module.write_text("IDENTITY = " + repr(checkout.name), encoding="utf-8")
            if checkout == current:
                expected.append(str(module.resolve()))
            else:
                old_sources.append(str(source))
    monkeypatch.setenv("PYTHONPATH", os.pathsep.join(old_sources))
    output = tmp_path / "selected-imports.json"
    command = [
        sys.executable,
        "-c",
        "import json,sys; from pathlib import Path; import checkout_cli_probe as c,checkout_optimizer_probe as o; Path(sys.argv[1]).write_text(json.dumps([str(Path(c.__file__).resolve()),str(Path(o.__file__).resolve())]))",
        str(output),
    ]
    if entry == "qa":
        monkeypatch.setattr(qa, "__file__", str(current / "tools/qa.py"))
        assert qa._run(command) == 0
    else:
        import subprocess

        completed = subprocess.run(
            command, cwd=current, env=run_source.source_environment(current, tmp_path / "run"), check=False
        )
        assert completed.returncode == 0
    assert json.loads(output.read_text()) == expected
