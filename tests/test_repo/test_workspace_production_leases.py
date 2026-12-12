"""Release work and final packages keep independent ownership inside leased trees."""

from __future__ import annotations

import json
from datetime import UTC, datetime, timedelta

import pytest
from tests.support.housekeeping import create_lease, create_workspace
from tools import process_identity, workspace_cleanup, workspace_root
from tools.run_lease import lease_payload

pytestmark = pytest.mark.unit

_RELEASE_RUNS = [
    ("msix", "msix-build-work"),
    ("msix", "msix-publication"),
    ("macos", "macos-package"),
    ("macos", "macos-publication"),
    ("macos", "macos-candidate"),
    ("windows", "portable-smoke"),
    ("verify-packaged-gui", "packaged-gui-verification"),
]


def _marker(root, owner, kind, state="active"):
    root.mkdir(parents=True, exist_ok=True)
    marker = root / workspace_cleanup.LEASE_NAME
    payload = lease_payload(root, owner=f"docwen.release.{owner}", kind=kind, state=state)
    marker.write_text(json.dumps(payload), encoding="utf-8")
    return marker


def _explicit(workspace, target):
    return workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[target], reason="test")


def _exited(patch):
    patch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(False))


def test_real_msix_work_protects_staging_and_rechecks_saved_plan(tmp_path, monkeypatch):
    from scripts.release import build_msix

    _, workspace = create_workspace(tmp_path.resolve())
    monkeypatch.setattr(build_msix, "resolve_workspace_root", lambda _: workspace)
    work = build_msix._create_work_root(workspace / "temp" / "msix")
    staging = work.root / "staging"
    staging.mkdir()
    with pytest.raises(workspace_cleanup.HousekeepingError, match="production_work_subtree"):
        _explicit(workspace, staging)
    with monkeypatch.context() as patch:
        _exited(patch)
        plan = _explicit(workspace, work.root)
        saved = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "msix.json")
    monkeypatch.setattr(workspace_cleanup.ApplyJournal, "begin", lambda *_: pytest.fail("unexpected mutation"))
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
    build_msix._verify_work(work)
    assert staging.is_dir()


@pytest.mark.parametrize(("owner", "kind"), _RELEASE_RUNS)
def test_ancestor_lease_added_after_planning_stops_child_apply(tmp_path, monkeypatch, owner, kind):
    _, workspace = create_workspace(tmp_path.resolve())
    work = workspace / "build" / "run"
    staging = work / "staging"
    staging.mkdir(parents=True)
    plan = _explicit(workspace, staging)
    saved = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "child.json")
    marker = _marker(work, owner, kind)
    monkeypatch.setattr(workspace_cleanup.ApplyJournal, "begin", lambda *_: pytest.fail("unexpected mutation"))
    with pytest.raises(workspace_cleanup.HousekeepingError, match="production_work_subtree"):
        workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
    assert staging.is_dir() and marker.is_file()


@pytest.mark.parametrize(("owner", "kind"), _RELEASE_RUNS)
def test_nested_production_lease_is_not_fixture_payload(tmp_path, monkeypatch, owner, kind):
    _, workspace = create_workspace(tmp_path.resolve())
    outer = workspace / "temp" / "outer"
    create_lease(outer, created_at=datetime.now(UTC), state="completed-success")
    root = outer / "nested" / "release"
    marker = _marker(root, owner, kind)
    child = root / "staging"
    child.mkdir()
    for target in (outer, root):
        with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
            _explicit(workspace, target)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="production_work_subtree"):
        _explicit(workspace, child)
    assert not workspace_cleanup.create_plan(workspace_root=workspace)["entries"]
    preview = workspace_cleanup.cleanup(workspace_root=workspace, max_age=timedelta(), apply=False)
    assert not preview["eligible"]
    with monkeypatch.context() as patch:
        _exited(patch)
        automatic = workspace_cleanup.create_plan(workspace_root=workspace)
        assert not automatic["entries"]
        assert "requires_review" in automatic["observations"]["skipped"][0]["reason"]
        if kind == "macos-candidate":
            with pytest.raises(workspace_cleanup.HousekeepingError, match="production_candidate_requires_exact_target"):
                _explicit(workspace, outer)
            return
        (entry,) = _explicit(workspace, outer)["entries"]
        assert {lease["path"] for lease in entry["identity"]["leases"]} == {
            workspace_cleanup.LEASE_NAME,
            marker.relative_to(outer).as_posix(),
        }
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)


@pytest.mark.parametrize(("owner", "kind"), _RELEASE_RUNS)
def test_nested_production_recovery_survives_lost_marker(tmp_path, owner, kind):
    _, workspace = create_workspace(tmp_path.resolve())
    outer = workspace / "build" / "outer"
    create_lease(outer, created_at=datetime.now(UTC), state="completed-success")
    root = outer / "stage" / "run"
    marker = _marker(root, owner, kind)
    lease = json.loads(marker.read_bytes())
    marker.rename(tmp_path / "former-marker")
    recovery = root.with_suffix(".recovery.json")
    recovery.write_text(json.dumps({"schema": "docwen.managed-run-recovery.v1", "lease": lease}))
    for target in (outer, root):
        with pytest.raises(workspace_cleanup.HousekeepingError, match="pending_run_recovery"):
            _explicit(workspace, target)
    assert not workspace_cleanup.create_plan(workspace_root=workspace)["entries"]


def test_completed_macos_candidate_in_registered_checkout_is_kept(tmp_path, monkeypatch):
    engineering = tmp_path.resolve()
    repository = engineering / "repos" / "docwen"
    (repository / ".git").mkdir(parents=True)
    workspace = workspace_root.initialize_workspace(engineering / "runtime", [repository])
    candidate = repository / "build" / "macos-publication"
    _marker(candidate, "macos", "macos-candidate", "completed-success")
    (candidate / "DocWen.tar.gz").write_bytes(b"candidate")
    _exited(monkeypatch)
    plan = workspace_cleanup.create_plan(workspace_root=workspace)
    assert not plan["entries"]
    (hold,) = plan["observations"]["skipped"]
    assert hold["path"] == str(candidate)
    assert hold["reason"] == "production_output_requires_review"
    assert "release owner" in hold["action"]


def test_candidate_requires_its_own_explicit_entry_after_owner_exit(tmp_path, monkeypatch):
    _, workspace = create_workspace(tmp_path.resolve())
    root = workspace / "build" / "output"
    _marker(root, "macos", "macos-candidate", "completed-success")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        _explicit(workspace, root)
    _exited(monkeypatch)
    (entry,) = _explicit(workspace, root)["entries"]
    workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="production_output_requires_review"):
        workspace_cleanup._revalidate_entry({**entry, "source": "lease-policy"}, workspace=workspace)


def test_automatic_plan_rejects_release_work_that_lost_its_lease(tmp_path, monkeypatch):
    _, workspace = create_workspace(tmp_path.resolve())
    work = workspace / "build" / "work"
    marker = _marker(work, "msix", "msix-build-work", "completed-success")
    _exited(monkeypatch)
    assert [item["path"] for item in workspace_cleanup.create_plan(workspace_root=workspace)["entries"]] == [str(work)]
    snapshot = workspace_cleanup._snapshot_tree

    def lose_marker(root):
        marker.rename(tmp_path / "old-marker")
        return snapshot(root)

    monkeypatch.setattr(workspace_cleanup, "_snapshot_tree", lose_marker)
    plan = workspace_cleanup.create_plan(workspace_root=workspace)
    assert not plan["entries"]
    assert "automatic_root_lease_missing" in plan["observations"]["skipped"][0]["reason"]


@pytest.mark.parametrize("owner", ["msix", "macos"])
def test_dead_publication_staging_requires_review(tmp_path, monkeypatch, owner):
    _, workspace = create_workspace(tmp_path.resolve())
    stage = workspace / "temp" / "publication"
    _marker(stage, owner, f"{owner}-publication", "completed-success")
    _exited(monkeypatch)
    assert not workspace_cleanup.create_plan(workspace_root=workspace)["entries"]
    (entry,) = _explicit(workspace, stage)["entries"]
    workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="production_output_requires_review"):
        workspace_cleanup._revalidate_entry({**entry, "source": "lease-policy"}, workspace=workspace)


@pytest.mark.parametrize(
    ("owner", "kind"), [("msix", "macos-package"), ("macos", "unknown"), ("qa", "msix-build-work")]
)
def test_mismatched_release_identity_cannot_hide_inside_outer_lease(tmp_path, owner, kind):
    _, workspace = create_workspace(tmp_path.resolve())
    outer = workspace / "temp" / "outer"
    create_lease(outer, created_at=datetime.now(UTC), state="completed-success")
    _marker(outer / "work", owner, kind)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="invalid_production_work_lease"):
        _explicit(workspace, outer)
