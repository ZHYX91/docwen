"""Selecting a child must respect each live owner up to its managed boundary."""

from __future__ import annotations

import json
from datetime import UTC, datetime

import pytest
from tests.support.housekeeping import create_lease, create_workspace
from tools import process_identity, workspace_cleanup
from tools.run_lease import lease_payload

pytestmark = pytest.mark.unit


def _activate(root):
    marker = root / workspace_cleanup.LEASE_NAME
    payload = lease_payload(root, owner="docwen.tools.qa", kind="pytest-runtime")
    marker.write_text(json.dumps(payload), encoding="utf-8")
    return marker


def _plan(workspace, child):
    return workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=(child,), reason="test")


@pytest.mark.parametrize("ancestor", ["parent", "outer", "boundary"])
def test_live_qa_ancestor_blocks_unleased_snapshot(tmp_path, ancestor):
    _, workspace = create_workspace(tmp_path.resolve())
    boundary = workspace / "temp"
    outer = boundary / "qa"
    parent = outer / "run"
    if ancestor == "parent":
        parent.mkdir(parents=True)
    else:
        create_lease(parent, created_at=datetime.now(UTC), state="completed-success")
    child = parent / "snapshot"
    child.mkdir()
    _activate({"parent": parent, "outer": outer, "boundary": boundary}[ancestor])
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        _plan(workspace, child)


def test_qa_ancestor_acquired_during_planning_stops_child_plan(tmp_path, monkeypatch):
    _, workspace = create_workspace(tmp_path.resolve())
    child = workspace / "temp" / "qa" / "snapshot"
    child.mkdir(parents=True)
    original = workspace_cleanup._snapshot_tree

    def snapshot(root):
        result = original(root)
        _activate(child.parent)
        return result

    monkeypatch.setattr(workspace_cleanup, "_snapshot_tree", snapshot)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        _plan(workspace, child)


@pytest.mark.parametrize("when", ["after-save", "during-preflight", "during-final-scan"])
def test_qa_ancestor_acquired_after_planning_stops_apply(tmp_path, monkeypatch, when):
    _, workspace = create_workspace(tmp_path.resolve())
    child = workspace / "temp" / "qa" / "snapshot"
    child.mkdir(parents=True)
    saved = workspace_cleanup.save_plan(_plan(workspace, child), workspace / "diagnostics" / "plan.json")
    original = workspace_cleanup._snapshot_tree
    scans = 0

    def snapshot(root):
        nonlocal scans
        result = original(root)
        scans += 1
        if (when, scans) in {("during-preflight", 1), ("during-final-scan", 2)}:
            _activate(child.parent)
        return result

    if when == "after-save":
        _activate(child.parent)
    monkeypatch.setattr(workspace_cleanup, "_snapshot_tree", snapshot)
    monkeypatch.setattr(workspace_cleanup.ApplyJournal, "begin", lambda *_: pytest.fail("unexpected mutation"))
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
    assert scans == {"after-save": 0, "during-preflight": 1, "during-final-scan": 2}[when]
    assert child.is_dir()


def test_dead_ancestor_allows_explicit_child_until_its_owner_is_live(tmp_path, monkeypatch):
    _, workspace = create_workspace(tmp_path.resolve())
    child = workspace / "build" / "qa" / "snapshot"
    child.mkdir(parents=True)
    marker = _activate(child.parent)
    payload = json.loads(marker.read_bytes())
    payload["processIdentity"] = "windows-filetime:0000000000000001"
    marker.write_text(json.dumps(payload), encoding="utf-8")
    monkeypatch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(False))
    (entry,) = _plan(workspace, child)["entries"]
    assert entry["identity"]["leases"] == []
    monkeypatch.setattr(
        process_identity,
        "observe",
        lambda pid: process_identity.ProcessObservation(True, "windows-filetime:0000000000000002"),
    )
    workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    monkeypatch.setattr(
        process_identity, "observe", lambda pid: process_identity.ProcessObservation(True, payload["processIdentity"])
    )
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)


@pytest.mark.parametrize("change", [{"pid": None}, {"pid": True}, {"root": "different"}])
def test_unverifiable_ancestor_is_not_treated_as_exited(tmp_path, change):
    _, workspace = create_workspace(tmp_path.resolve())
    child = workspace / "temp" / "qa" / "snapshot"
    child.mkdir(parents=True)
    marker = _activate(child.parent)
    marker.write_text(json.dumps({**json.loads(marker.read_bytes()), **change}), encoding="utf-8")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="invalid_ancestor_lease"):
        _plan(workspace, child)
