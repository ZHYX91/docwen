from __future__ import annotations

import hashlib
import json
import os
from functools import partial
from pathlib import Path

import pytest
from tools import acceptance_closeout, workspace_cleanup, workspace_root

pytestmark = pytest.mark.unit


def _workspace(tmp_path: Path) -> Path:
    workspace = tmp_path / ".workspace"
    workspace.mkdir()
    (workspace / "README.md").write_text("# DocWen 本地工作区\n", encoding="utf-8")
    for name in workspace_root._GOVERNANCE_DIRECTORIES:
        (workspace / name).mkdir()
    return workspace


def _leased_run(workspace: Path, *, state: str, pid: int = 999_999_999, name: str = "acceptance-run") -> Path:
    run = (workspace / "temp" / name).resolve()
    run.mkdir()
    (run / workspace_cleanup.LEASE_NAME).write_text(
        json.dumps(
            {
                "schemaVersion": 1,
                "owner": "docwen.tests.acceptance",
                "kind": "acceptance-run",
                "pid": pid,
                "createdAt": "2026-09-02T00:00:00Z",
                "state": state,
                "root": str(run),
            }
        )
        + "\n",
        encoding="utf-8",
    )
    (run / "summary.log").write_bytes(b"passed\n")
    return run


def test_openclaw_failure_closeout_reuses_saved_plan(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    workspace = _workspace(tmp_path).rename(tmp_path / "runtime")
    (tmp_path / "repos" / "docwen-openclaw").mkdir(parents=True)
    (workspace / "workspace.json").write_text(
        json.dumps({"schema": "docwen.workspace.v2", "repositories": ["repos/docwen-openclaw"]}), encoding="utf-8"
    )
    run = workspace / "acceptance" / "openclaw-3.1.4-20261120" / "build" / "oc-release-test01"
    run.mkdir(parents=True)
    marker = run / workspace_cleanup.LEASE_NAME
    lease = {
        "schemaVersion": 1,
        "owner": "docwen.openclaw.release",
        "kind": "openclaw-release-work",
        "root": str(run),
        "pid": 999_999_999,
        "processIdentity": "windows-filetime:01dd78e60834265a",
        "createdAt": "2026-11-20T11:55:28Z",
        "state": "retained-failure",
    }
    marker.write_text(json.dumps(lease), encoding="utf-8")
    (run / "summary.log").write_bytes(b"Gateway rejected the test input\n")
    request = partial(
        acceptance_closeout.close_run,
        workspace_root=workspace,
        run_root=run,
        candidate_id="openclaw-3.1.4",
        gate="gateway-test01",
        subject_name="plugin.tgz",
        subject_sha256="0" * 64,
        subject_bytes=0,
        result="failed",
        reason="superseded failure",
        evidence_files=("summary.log",),
    )
    monkeypatch.setattr(workspace_cleanup, "_lease_process_alive", lambda _: True)
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="run_owner_still_alive"):
        request()
    monkeypatch.setattr(workspace_cleanup, "_lease_process_alive", lambda _: False)
    marker.write_text(json.dumps({**lease, "owner": "docwen.other"}), encoding="utf-8")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="openclaw_failure_lease_required"):
        request()
    marker.write_text(json.dumps(lease), encoding="utf-8")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="protected_target"):
        workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=(run.parent,), reason="too broad")

    if os.name == "nt":
        with pytest.raises(workspace_cleanup.HousekeepingError, match="openclaw_failure_requires_recycle"):
            workspace_cleanup.create_plan(
                workspace_root=workspace, explicit_targets=(run,), reason="test", disposition="delete"
            )
    plan = workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=(run,), reason="test")
    assert plan["entries"][0]["source"] == "openclaw-failure"
    assert plan["entries"][0]["allowedBoundary"] == str(run.parent)

    def read_saved_plan(path: Path, *, workspace_root: Path) -> dict:
        saved = workspace_cleanup.load_plan(path, workspace_root=workspace_root)
        assert saved["entries"][0]["path"] == str(run)
        assert saved["disposition"] == ("recycle" if os.name == "nt" else "delete")
        workspace_cleanup._revalidate_entry(saved["entries"][0], workspace=workspace_root)
        (run / "summary.log").unlink()
        marker.unlink()
        run.rmdir()
        return {"status": "fixture-completed"}

    monkeypatch.setattr(workspace_cleanup, "apply_saved_plan", read_saved_plan)
    result = json.loads(request().read_text(encoding="utf-8"))
    assert not run.exists()
    assert result["rawRunRemoved"] and result["result"] == "failed"
    assert result["originalLease"] == lease
    assert result["evidence"][0]["text"] == "Gateway rejected the test input\n"


def test_closeout_writes_compact_receipt_and_removes_raw_run(tmp_path: Path) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="completed-success")
    subject = b"candidate"

    receipt = acceptance_closeout.close_run(
        workspace_root=workspace,
        run_root=run,
        candidate_id="candidate-1",
        gate="office-host",
        subject_name="DocWen.zip",
        subject_sha256=hashlib.sha256(subject).hexdigest(),
        subject_bytes=len(subject),
        limitations=("WPS not selected",),
    )

    assert not run.exists()
    payload = json.loads(receipt.read_text(encoding="utf-8"))
    assert payload["schema"] == acceptance_closeout.RECEIPT_SCHEMA
    assert payload["candidateId"] == "candidate-1"
    assert payload["gate"] == "office-host"
    assert payload["result"] == "passed"
    assert payload["rawRunRemoved"] is True
    assert payload["limitations"] == ["WPS not selected"]
    remaining = list((workspace / "diagnostics").iterdir())
    assert {path.suffix for path in remaining} == {".json", ".lock"}
    progress = json.loads(next(path for path in remaining if path.suffix == ".json").read_text())
    assert progress["pending"] is None
    assert progress["completed"][0]["path"] == str(run)


@pytest.mark.parametrize("pid", [None, 0, -1, "123", True, 1.0])
def test_closeout_rejects_invalid_lease_pid_before_receipt(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, pid
) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="completed-success")
    marker = run / workspace_cleanup.LEASE_NAME
    marker.write_text(json.dumps({**json.loads(marker.read_bytes()), "pid": pid}), encoding="utf-8")
    monkeypatch.setattr(workspace_cleanup, "create_plan", lambda **kwargs: pytest.fail("unexpected plan"))
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="invalid_lease_pid"):
        acceptance_closeout.close_run(
            workspace_root=workspace,
            run_root=run,
            candidate_id="invalid",
            gate="test",
            subject_name="candidate.zip",
            subject_sha256="0" * 64,
            subject_bytes=0,
        )
    assert not list((workspace / "acceptance").iterdir())
    assert marker.exists()


def test_closeout_rejects_nonterminal_or_live_run(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="active", pid=1234)
    monkeypatch.setattr(workspace_cleanup, "_process_alive", lambda pid: pid == 1234)

    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="run_not_success_terminal"):
        acceptance_closeout.close_run(
            workspace_root=workspace,
            run_root=run,
            candidate_id="candidate-1",
            gate="office-host",
            subject_name="DocWen.zip",
            subject_sha256="0" * 64,
            subject_bytes=0,
        )

    assert run.is_dir()


@pytest.mark.parametrize("result", ["failed", "superseded"])
def test_closeout_preserves_failure_state(tmp_path: Path, result: str) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="retained-failure")
    close = partial(
        acceptance_closeout.close_run,
        workspace_root=workspace,
        run_root=run,
        candidate_id="candidate-2",
        gate="source",
        subject_name="candidate.zip",
        subject_sha256="0" * 64,
        subject_bytes=0,
        result=result,
    )
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="reason_required"):
        close()
    assert run.exists()
    (run / "summary.log").write_bytes(b"Assertion failed: target changed\n")
    receipt = close(
        reason="Original assertion failed; replaced by candidate-3/source.", evidence_files=("summary.log",)
    )
    payload = json.loads(receipt.read_text())
    assert payload["result"] == result
    assert payload["originalLease"]["state"] == "retained-failure"
    assert payload["rawRunRemoved"]
    assert payload["evidence"][0]["text"] == "Assertion failed: target changed\n"


def test_closeout_cleanup_failure_preserves_receipt_and_raw_run(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="retained-failure")

    def fail(*args: object, **kwargs: object) -> None:
        raise PermissionError("denied")

    monkeypatch.setattr(workspace_cleanup, "apply_saved_plan", fail)
    with pytest.raises(PermissionError, match="denied"):
        acceptance_closeout.close_run(
            workspace_root=workspace,
            run_root=run,
            candidate_id="failure",
            gate="test",
            subject_name="candidate.zip",
            subject_sha256="0" * 64,
            subject_bytes=0,
            result="failed",
            reason="original failure",
            evidence_files=("summary.log",),
        )
    payload = json.loads((workspace / "acceptance/failure--test.json").read_text())
    assert payload["result"] == "failed"
    assert payload["cleanupError"] == "PermissionError: denied"
    assert payload["rawRunRemoved"] is False
    assert run.exists()
    assert payload["evidence"][0]["text"] == "passed\n"


@pytest.mark.parametrize("relative", ["../secret.txt", ".env", "missing.log"])
def test_closeout_rejects_unsafe_evidence_before_cleanup(tmp_path: Path, relative: str) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="completed-success")
    (run / ".env").write_text("secret")
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError):
        acceptance_closeout.close_run(
            workspace_root=workspace,
            run_root=run,
            candidate_id="invalid",
            gate="test",
            subject_name="candidate.zip",
            subject_sha256="0" * 64,
            subject_bytes=0,
            evidence_files=(relative,),
        )
    assert run.exists()
    assert not list((workspace / "acceptance").iterdir())


@pytest.mark.parametrize(
    ("change", "error"),
    [
        ("unleased-root", "root_changed"),
        ("cloned-root", "root_changed"),
        ("no-marker", "lease_changed"),
        ("marker-digest", "lease_changed"),
        ("marker-copy", "input_changed"),
        ("evidence-copy", "input_changed"),
        ("evidence-digest", "input_changed"),
        ("after-save", "input_changed"),
        ("another-plan", "plan_changed"),
    ],
)
def test_closeout_binds_original_run_before_apply(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, change: str, error: str
) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="retained-failure")
    marker = run / workspace_cleanup.LEASE_NAME
    summary = run / "summary.log"
    original = marker.read_bytes()
    create = workspace_cleanup.create_plan
    save = workspace_cleanup.save_plan

    def plan_with_change(**kwargs):
        if change in {"unleased-root", "cloned-root"}:
            run.rename(tmp_path / "original-run")
            run.mkdir()
            if change == "cloned-root":
                marker.write_bytes(original)
            summary.write_bytes(b"passed\n")
        elif change == "no-marker":
            marker.rename(tmp_path / "original-marker")
        elif change == "marker-digest":
            marker.write_bytes(original + b" ")
        elif change in {"marker-copy", "evidence-copy"}:
            path = marker if change == "marker-copy" else summary
            old = path.rename(tmp_path / "original-file")
            path.write_bytes(old.read_bytes())
        elif change == "evidence-digest":
            summary.write_bytes(b"failed\n")
        plan = create(**kwargs)
        if change in {"unleased-root", "no-marker"}:
            assert plan["entries"][0]["identity"]["leases"] == []
        return plan

    def save_with_change(plan, path):
        if change == "another-plan":
            plan = create(workspace_root=workspace, explicit_targets=(run,), reason="another plan")
        saved = save(plan, path)
        if change == "after-save":
            summary.write_bytes(b"failed\n")
        return saved

    monkeypatch.setattr(workspace_cleanup, "create_plan", plan_with_change)
    monkeypatch.setattr(workspace_cleanup, "save_plan", save_with_change)
    monkeypatch.setattr(workspace_cleanup, "apply_saved_plan", lambda *a, **kw: pytest.fail("unexpected apply"))
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match=error):
        acceptance_closeout.close_run(
            workspace_root=workspace,
            run_root=run,
            candidate_id="changed",
            gate="test",
            subject_name="candidate.zip",
            subject_sha256="0" * 64,
            subject_bytes=0,
            result="failed",
            reason="original failure",
            evidence_files=("summary.log",),
        )
    payload = json.loads((workspace / "acceptance/changed--test.json").read_text())
    assert payload["cleanupStage"] == "preflight"
    assert error in payload["cleanupError"]
    assert payload["originalLease"] == json.loads(original)
    assert payload["result"] == "failed" and payload["reason"] == "original failure"
    assert payload["evidence"][0]["text"] == "passed\n"
    assert payload["rawRunRemoved"] is False and payload["runSummary"] is None
    assert summary.exists()


def test_preflight_failure_keeps_evidence_and_stage(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="completed-success")

    def fail(**kwargs: object) -> None:
        assert kwargs["disposition"] is None  # Delegate platform default to housekeeping.
        raise workspace_cleanup.HousekeepingError("unsupported_reparse_tag")

    monkeypatch.setattr(workspace_cleanup, "create_plan", fail)
    with pytest.raises(workspace_cleanup.HousekeepingError):
        acceptance_closeout.close_run(
            workspace_root=workspace,
            run_root=run,
            candidate_id="preflight",
            gate="test",
            subject_name="candidate.zip",
            subject_sha256="0" * 64,
            subject_bytes=0,
            evidence_files=("summary.log",),
        )
    payload = json.loads((workspace / "acceptance/preflight--test.json").read_text())
    assert payload["cleanupStage"] == "preflight"
    assert payload["rawRunRemoved"] is False
    assert payload["runSummary"] is None
    assert payload["evidence"][0]["text"] == "passed\n"
    assert run.exists()


def _close_fixture(workspace: Path, run: Path) -> Path:
    return acceptance_closeout.close_run(
        workspace_root=workspace,
        run_root=run,
        candidate_id="failure",
        gate="test",
        subject_name="candidate.zip",
        subject_sha256="0" * 64,
        subject_bytes=0,
        result="failed",
        reason="original failure",
        evidence_files=("summary.log",),
    )


@pytest.mark.parametrize("name", [".failure--test.json.tmp", "failure--test.json"])
def test_preexisting_closeout_files_are_never_reused(tmp_path, monkeypatch, name):
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="retained-failure")
    original = workspace / "acceptance" / name
    original.write_bytes(b"original")
    monkeypatch.setattr(workspace_cleanup, "create_plan", lambda **kw: pytest.fail("unexpected plan"))
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match=r"receipt_.*exists"):
        _close_fixture(workspace, run)
    assert original.read_bytes() == b"original"
    assert run.is_dir()


def test_first_publication_refuses_an_entry_added_after_claim(tmp_path, monkeypatch):
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="retained-failure")
    receipt = workspace / "acceptance" / "failure--test.json"
    publish = acceptance_closeout._atomic_json

    def competing_publish(path, payload, **kwargs):
        if path == receipt:
            receipt.write_bytes(b"competing receipt")
        return publish(path, payload, **kwargs)

    monkeypatch.setattr(acceptance_closeout, "_atomic_json", competing_publish)
    monkeypatch.setattr(workspace_cleanup, "create_plan", lambda **kw: pytest.fail("unexpected plan"))
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="receipt_exists"):
        _close_fixture(workspace, run)
    assert receipt.read_bytes() == b"competing receipt"
    assert list(receipt.parent.iterdir()) == [receipt]
    assert run.is_dir()


def test_same_key_excludes_other_runs_from_initial_write_through_apply(tmp_path, monkeypatch):
    workspace = _workspace(tmp_path)
    first = _leased_run(workspace, state="retained-failure")
    second = _leased_run(workspace, state="retained-failure", name="other")
    publish = acceptance_closeout._atomic_json
    stages = []

    def check_competitor(stage):
        stages.append(stage)
        with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="receipt_claim_exists"):
            _close_fixture(workspace, second)

    def checked_publish(path, payload, **kwargs):
        if path.parent == workspace / "acceptance":
            check_competitor(payload.get("cleanupStage", "initial"))
        return publish(path, payload, **kwargs)

    def apply_fixture(*args, **kwargs):
        check_competitor("during-apply")
        first.rename(tmp_path / "preserved-fixture")
        return {"status": "fixture-completed"}

    monkeypatch.setattr(acceptance_closeout, "_atomic_json", checked_publish)
    monkeypatch.setattr(workspace_cleanup, "apply_saved_plan", apply_fixture)
    receipt = _close_fixture(workspace, first)
    assert stages == ["initial", "apply", "during-apply", "complete"]
    assert second.is_dir()
    assert json.loads(receipt.read_bytes())["originalLease"]["root"] == str(first)
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="receipt_exists"):
        _close_fixture(workspace, second)


@pytest.mark.parametrize("stage", ["preflight", "apply-error", "complete"])
@pytest.mark.parametrize("change", ["copy", "modify"])
def test_closeout_never_overwrites_replaced_receipt(tmp_path, monkeypatch, stage, change):
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="retained-failure")
    receipt = workspace / "acceptance" / "failure--test.json"
    create = workspace_cleanup.create_plan
    changed = []

    def replace_receipt():
        if change == "copy":
            saved = receipt.rename(tmp_path / "original")
            receipt.write_bytes(saved.read_bytes())
        else:
            receipt.write_bytes(b"changed")
        changed.append(receipt.read_bytes())

    def plan(**kwargs):
        if stage == "preflight":
            replace_receipt()
        return create(**kwargs)

    def apply_fixture(*args, **kwargs):
        assert stage != "preflight"
        replace_receipt()
        if stage == "apply-error":
            raise PermissionError("fixture failure")
        return {"status": "fixture-completed"}

    monkeypatch.setattr(workspace_cleanup, "create_plan", plan)
    monkeypatch.setattr(workspace_cleanup, "apply_saved_plan", apply_fixture)
    if stage == "apply-error":
        with pytest.raises(PermissionError, match="fixture failure"):
            _close_fixture(workspace, run)
    else:
        with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="closeout_record_changed"):
            _close_fixture(workspace, run)
    assert changed == [receipt.read_bytes()]
    assert list(receipt.parent.iterdir()) == [receipt]
    assert run.is_dir()
    (provisional,) = (workspace / "diagnostics").glob("acceptance-closeout-failure-*.json")
    assert json.loads(provisional.read_bytes())["originalLease"]["root"] == str(run)


def test_replaced_claim_stops_before_apply_and_preserves_new_directory(tmp_path, monkeypatch):
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="retained-failure")
    claim = workspace / "acceptance" / ".failure--test.json.tmp"
    create = workspace_cleanup.create_plan

    def change_claim(**kwargs):
        claim.rename(tmp_path / "old-claim")
        claim.mkdir()
        return create(**kwargs)

    monkeypatch.setattr(workspace_cleanup, "create_plan", change_claim)
    monkeypatch.setattr(workspace_cleanup, "apply_saved_plan", lambda *a, **kw: pytest.fail("unexpected apply"))
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="receipt_claim_changed"):
        _close_fixture(workspace, run)
    assert claim.is_dir() and run.is_dir()


@pytest.mark.parametrize("area", ["temp", "build", "acceptance"])
@pytest.mark.parametrize("alias", ["root", "ancestor"])
def test_run_alias_cannot_select_another_terminal_lease(tmp_path, monkeypatch, area, alias):
    workspace = _workspace(tmp_path)
    other = _leased_run(workspace, state="retained-failure")
    requested = workspace / area / "requested"
    if alias == "ancestor":
        requested /= other.name
    resolve = Path.resolve

    def redirect(path, strict=False):
        return other if path == requested else resolve(path, strict=strict)

    monkeypatch.setattr(Path, "resolve", redirect)
    monkeypatch.setattr(acceptance_closeout, "_read_input", lambda *a, **kw: pytest.fail("read another lease"))
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="linked_acceptance_run"):
        _close_fixture(workspace, requested)
    assert (other / "summary.log").read_bytes() == b"passed\n"
    assert not list((workspace / "acceptance").glob("*.json"))


def test_drive_root_relative_evidence_cannot_name_a_sibling_run(tmp_path, monkeypatch):
    workspace = _workspace(tmp_path)
    run = _leased_run(workspace, state="completed-success")
    sibling = _leased_run(workspace, state="completed-success", name="another-run")
    log = sibling / "summary.log"
    rooted = "\\" + "\\".join(log.parts[1:])
    monkeypatch.setattr(workspace_cleanup, "create_plan", lambda **kw: pytest.fail("unexpected cleanup"))
    with pytest.raises(acceptance_closeout.AcceptanceCloseoutError, match="evidence_path_outside_run"):
        acceptance_closeout.close_run(
            workspace_root=workspace,
            run_root=run,
            candidate_id="sibling",
            gate="test",
            subject_name="candidate.zip",
            subject_sha256="0" * 64,
            subject_bytes=0,
            evidence_files=(rooted,),
        )
    assert run.exists() and log.is_file()
    assert not list((workspace / "acceptance").iterdir())
