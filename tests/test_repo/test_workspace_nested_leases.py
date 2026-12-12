"""Nested QA runs retain ownership even inside an expired release workspace."""

from __future__ import annotations

import json
from datetime import timedelta

import pytest
from tests.support.housekeeping import create_workspace
from tools import process_identity, qa, workspace_cleanup
from tools.run_lease import lease_payload

pytestmark = pytest.mark.unit


def _runs(tmp_path):
    _, workspace = create_workspace(tmp_path.resolve())
    outer = workspace / "temp" / "release"
    child = outer / "stage" / "pytest"
    child.mkdir(parents=True)
    payload = lease_payload(outer, owner="docwen.release.macos", kind="macos-package", state="retained-failure")
    payload.update(pid=999_999_999, createdAt="2020-01-01T00:00:00Z")
    payload.pop("processIdentity", None)
    (outer / workspace_cleanup.LEASE_NAME).write_text(json.dumps(payload), encoding="utf-8")
    return workspace, outer, child


def _plan(workspace, *targets):
    return workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=targets, reason="test")


@pytest.mark.parametrize("state", ["active", "completed-success"])
def test_running_qa_child_blocks_expired_package_cleanup(tmp_path, state):
    workspace, outer, child = _runs(tmp_path)
    qa._write_runtime_lease(child, state=state)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        _plan(workspace, outer)
    automatic = _plan(workspace)
    assert not automatic["entries"]
    assert "lease_process_alive" in automatic["observations"]["skipped"][0]["reason"]
    assert not workspace_cleanup.cleanup(workspace_root=workspace, max_age=timedelta(), apply=False)["eligible"]


@pytest.mark.parametrize("explicit", [False, True])
def test_saved_parent_plan_rechecks_nested_qa_owner(tmp_path, monkeypatch, explicit):
    workspace, outer, child = _runs(tmp_path)
    qa._write_runtime_lease(child, state="active")
    with monkeypatch.context() as patch:
        patch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(False))
        plan = _plan(workspace, outer) if explicit else _plan(workspace)
        (entry,) = plan["entries"]
        assert {lease["path"] for lease in entry["identity"]["leases"]} == {
            workspace_cleanup.LEASE_NAME,
            "stage/pytest/" + workspace_cleanup.LEASE_NAME,
        }
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
        saved = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "parent.json")
    monkeypatch.setattr(workspace_cleanup.ApplyJournal, "begin", lambda *_: pytest.fail("unexpected mutation"))
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
    assert child.is_dir()


def test_nested_manual_hold_requires_exact_explicit_target(tmp_path, monkeypatch):
    workspace, outer, child = _runs(tmp_path)
    qa._write_runtime_lease(outer, state="completed-success")
    qa._write_runtime_lease(child, state="retained-manual")
    grandchild = child / "snapshot"
    grandchild.mkdir()
    monkeypatch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(False))
    automatic = _plan(workspace)
    assert not automatic["entries"]
    assert "manual_retention_held" in automatic["observations"]["skipped"][0]["reason"]
    for target in (outer, grandchild):
        with pytest.raises(workspace_cleanup.HousekeepingError, match="manual_retention_held"):
            _plan(workspace, target)
    (entry,) = _plan(workspace, child)["entries"]
    workspace_cleanup._revalidate_entry(entry, workspace=workspace)


def test_nested_lease_changed_after_snapshot_is_rejected(tmp_path, monkeypatch):
    workspace, outer, child = _runs(tmp_path)
    qa._write_runtime_lease(child, state="completed-success")
    monkeypatch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(False))
    (entry,) = workspace_cleanup.create_plan(
        workspace_root=workspace, explicit_targets=(outer,), reason="test", disposition="delete"
    )["entries"]
    snapshot = workspace_cleanup._snapshot_tree

    def hold_after_snapshot(root):
        result = snapshot(root)
        qa._write_runtime_lease(child, state="retained-manual")
        return result

    monkeypatch.setattr(workspace_cleanup, "_snapshot_tree", hold_after_snapshot)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="nested_lease_changed"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)


def test_nested_recovery_remains_a_hold_without_a_marker(tmp_path):
    workspace, outer, child = _runs(tmp_path)
    lease = lease_payload(child, owner="docwen.tools.qa", kind="pytest-runtime")
    child.with_suffix(".recovery.json").write_text(
        json.dumps({"schema": "docwen.managed-run-recovery.v1", "lease": lease}), encoding="utf-8"
    )
    with pytest.raises(workspace_cleanup.HousekeepingError, match="pending_run_recovery"):
        _plan(workspace, outer)
    assert not _plan(workspace)["entries"]


@pytest.mark.parametrize("fixture", ["foreign", "copied"])
def test_nested_fixture_does_not_claim_ownership(tmp_path, fixture):
    workspace, outer, child = _runs(tmp_path)
    data = lease_payload(child, owner="docwen.tools.qa", kind="pytest-runtime")
    if fixture == "foreign":
        data["owner"] = "fixture"
    else:
        data["root"] = str(tmp_path / "other")
    (child / workspace_cleanup.LEASE_NAME).write_text(json.dumps(data), encoding="utf-8")
    child.with_suffix(".recovery.json").write_text(json.dumps({"lease": data}), encoding="utf-8")
    (entry,) = _plan(workspace)["entries"]
    assert entry["path"] == str(outer)
    assert [lease["path"] for lease in entry["identity"]["leases"]] == [workspace_cleanup.LEASE_NAME]


@pytest.mark.parametrize("pid", [None, 0, -1, "123", True, 1.0])
@pytest.mark.parametrize("nested", [False, True])
def test_invalid_pid_cannot_authorize_automatic_or_explicit_cleanup(tmp_path, pid, nested):
    workspace, outer, child = _runs(tmp_path)
    root = child if nested else outer
    qa._write_runtime_lease(root, state="completed-success")
    marker = root / workspace_cleanup.LEASE_NAME
    marker.write_text(json.dumps({**json.loads(marker.read_bytes()), "pid": pid}), encoding="utf-8")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="invalid_lease_pid"):
        _plan(workspace, outer)
    automatic = _plan(workspace)
    assert not automatic["entries"]
    assert "invalid_lease_pid" in automatic["observations"]["skipped"][0]["reason"]
    assert not workspace_cleanup.cleanup(workspace_root=workspace, max_age=timedelta(), apply=False)["eligible"]
