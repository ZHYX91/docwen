from __future__ import annotations

import json
import os
import shutil
import subprocess
from datetime import UTC, datetime, timedelta
from pathlib import Path
from types import SimpleNamespace
from typing import cast

import pytest
from tools import process_identity, workspace_cleanup, workspace_root

pytestmark = pytest.mark.unit


def _workspace(tmp_path: Path) -> tuple[Path, Path]:
    engineering = tmp_path / "DocWen-Workspace"
    workspace = engineering / ".workspace"
    workspace.mkdir(parents=True)
    (workspace / "README.md").write_text("# DocWen 本地工作区\n", encoding="utf-8")
    for name in workspace_root._GOVERNANCE_DIRECTORIES:
        (workspace / name).mkdir()
    (engineering / "repos" / "docwen").mkdir(parents=True)
    return engineering, workspace


def _lease(
    root: Path,
    *,
    created_at: datetime,
    state: str,
    kind: str = "pytest-runtime",
    pid: int = 999_999_999,
) -> None:
    root.mkdir(parents=True)
    (root / workspace_cleanup.LEASE_NAME).write_text(
        json.dumps(
            {
                "schemaVersion": 1,
                "owner": "docwen.tools.qa",
                "kind": kind,
                "pid": pid,
                "createdAt": created_at.isoformat().replace("+00:00", "Z"),
                "state": state,
                "root": str(root.resolve()),
            }
        )
        + "\n",
        encoding="utf-8",
    )


@pytest.mark.parametrize("managed", ["temp", "build"])
@pytest.mark.parametrize("outer_lease", [False, True])
def test_live_production_output_blocks_direct_parent_and_child_plans(tmp_path, managed, outer_lease):
    from scripts.release import build_production_candidate as production

    _, workspace = _workspace(tmp_path.resolve())
    group = workspace / managed / "candidate"
    if outer_lease:
        _lease(group, created_at=datetime.now(UTC), state="completed-success")
    output = production._BuildLease.create(group / "output", kind="partial-production-output")
    for target in (output.root, group):
        with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
            workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[target], reason="test")
    child = output.root / "payload"
    child.mkdir()
    with pytest.raises(workspace_cleanup.HousekeepingError, match="production_output_subtree"):
        workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[child], reason="test")
    automatic = workspace_cleanup.create_plan(workspace_root=workspace)
    assert not automatic["entries"]
    assert "alive" in automatic["observations"]["skipped"][0]["reason"]
    output.verify()


@pytest.mark.parametrize("managed", ["temp", "build"])
def test_production_work_is_protected_inside_nested_leases(tmp_path, managed, monkeypatch):
    from scripts.release import build_production_candidate as production

    _, workspace = _workspace(tmp_path.resolve())
    outer = workspace / managed / "outer"
    _lease(outer, created_at=datetime.now(UTC), state="completed-success")
    work = production._BuildLease.create(outer / "work", kind="production-build-work")
    inner = production._BuildLease.create(work.root / "stage" / "inner", kind="production-build-work")
    source = inner.root / "source"
    source.mkdir()
    for target in (outer, work.root):
        with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
            workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[target], reason="test")
    for target in (work.root / "stage", inner.root, source):
        with pytest.raises(workspace_cleanup.HousekeepingError, match="production_work_subtree"):
            workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[target], reason="test")
    assert not workspace_cleanup.create_plan(workspace_root=workspace)["entries"]

    with monkeypatch.context() as patch:
        patch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(False))
        automatic = workspace_cleanup.create_plan(workspace_root=workspace)
        assert not automatic["entries"]
        assert "nested_production_work_requires_review" in automatic["observations"]["skipped"][0]["reason"]
        plan = workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[outer], reason="test")
        (entry,) = plan["entries"]
        assert {lease["path"] for lease in entry["identity"]["leases"]} == {
            marker.relative_to(outer).as_posix()
            for marker in (outer / workspace_cleanup.LEASE_NAME, work.marker, inner.marker)
        }
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    work.verify()
    inner.verify()


def test_nested_work_marker_holds_unreadable_sibling_recovery(tmp_path):
    from scripts.release import build_production_candidate as production

    _, workspace = _workspace(tmp_path.resolve())
    outer = workspace / "temp" / "outer"
    _lease(outer, created_at=datetime.now(UTC), state="completed-success")
    work = production._BuildLease.create(outer / "work", kind="production-build-work")
    work.root.with_suffix(".recovery.json").write_text("unreconciled")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="pending_run_recovery"):
        workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[outer], reason="test")
    work.verify()


def test_child_plan_rechecks_production_work_marker_on_ancestor(tmp_path):
    from tools.run_lease import lease_payload

    _, workspace = _workspace(tmp_path.resolve())
    work = workspace / "build" / "work"
    child = work / "source" / "files"
    child.mkdir(parents=True)
    plan = workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[child], reason="test")
    payload = lease_payload(work, owner=workspace_cleanup.PRODUCTION_BUILD_OWNER, kind="production-build-work")
    (work / workspace_cleanup.LEASE_NAME).write_text(json.dumps(payload))
    with pytest.raises(workspace_cleanup.HousekeepingError, match="production_work_subtree"):
        workspace_cleanup._revalidate_entry(plan["entries"][0], workspace=workspace)


def test_production_lease_process_and_marker_identity_rechecked_before_retirement(tmp_path, monkeypatch):
    from scripts.release import build_production_candidate as production

    _, workspace = _workspace(tmp_path.resolve())
    group = workspace / "build" / "candidate"
    output = production._BuildLease.create(group / "output", kind="partial-production-output")
    output.lease["outcome"] = "completed-success"
    output.save("retained-cleanup-failure")
    with monkeypatch.context() as patch:
        patch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(False))
        automatic = workspace_cleanup.create_plan(workspace_root=workspace)
        assert not automatic["entries"]
        assert automatic["observations"]["skipped"][0]["reason"] == "production_output_requires_review"
        plan = workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[group], reason="test")
        entry = plan["entries"][0]
        (lease,) = entry["identity"]["leases"]
        assert lease["path"] == "output/" + production.PRODUCTION_OUTPUT_LEASE
        assert lease["pid"] == os.getpid()
        assert lease.get("processIdentity") == output.lease.get("processIdentity")
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    output.marker.rename(group / "original")
    output.marker.write_bytes(output.marker_content)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="target_identity_changed"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)


def test_child_plan_cannot_bypass_lost_production_marker_recovery(tmp_path):
    _, workspace = _workspace(tmp_path)
    output = workspace / "temp" / "output"
    child = output / "payload"
    child.mkdir(parents=True)
    plan = workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[child], reason="test")
    output.with_suffix(".recovery.json").write_text("unreconciled")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="pending_run_recovery"):
        workspace_cleanup._revalidate_entry(plan["entries"][0], workspace=workspace)


@pytest.mark.parametrize("kind", ["production-build-work", "partial-production-output"])
def test_nested_production_recovery_holds_an_otherwise_eligible_outer_lease(tmp_path, kind):
    from scripts.release import build_production_candidate as production

    _, workspace = _workspace(tmp_path.resolve())
    group = workspace / "build" / "outer"
    _lease(group, created_at=datetime.now(UTC), state="completed-success")
    output = production._BuildLease.create(group / "nested" / "output", kind=kind)
    child = output.root / "source"
    child.mkdir()
    output.marker.unlink()
    plan = workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[group], reason="test")
    output.record_recovery(
        OSError("build failure"), "cleanup-recording", outcome="retained-failure", recording_error=OSError("locked")
    )
    for target in (group, output.root, child):
        with pytest.raises(workspace_cleanup.HousekeepingError, match="pending_run_recovery"):
            workspace_cleanup.create_plan(workspace_root=workspace, explicit_targets=[target], reason="test")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="pending_run_recovery"):
        workspace_cleanup._revalidate_entry(plan["entries"][0], workspace=workspace)
    assert not workspace_cleanup.create_plan(workspace_root=workspace)["entries"]


def test_retention_policy_cleans_success_immediately_and_bounds_failures() -> None:
    recent = timedelta(hours=1)

    assert workspace_cleanup.retention_decision(
        state="completed-success",
        age=timedelta(0),
        same_kind_rank=0,
    ) == {"eligible": True, "reason": "success_scratch"}
    assert workspace_cleanup.retention_decision(
        state="retained-failure",
        age=recent,
        same_kind_rank=0,
    ) == {"eligible": False, "reason": "failure_retained"}
    assert workspace_cleanup.retention_decision(
        state="retained-failure",
        age=recent,
        same_kind_rank=2,
    ) == {"eligible": True, "reason": "failure_retention_cap"}
    assert workspace_cleanup.retention_decision(
        state="retained-failure",
        age=timedelta(hours=72),
        same_kind_rank=0,
    ) == {"eligible": True, "reason": "failure_ttl_expired"}
    assert workspace_cleanup.retention_decision(
        state="retained-manual",
        age=timedelta(days=30),
        same_kind_rank=20,
    ) == {"eligible": False, "reason": "state_not_terminal"}
    assert workspace_cleanup.retention_decision(
        state="active",
        age=recent,
        same_kind_rank=0,
    ) == {"eligible": False, "reason": "abandoned_retained"}
    assert workspace_cleanup.retention_decision(
        state="active",
        age=timedelta(hours=72),
        same_kind_rank=0,
    ) == {"eligible": True, "reason": "abandoned_ttl_expired"}


def test_default_plan_covers_managed_roots_and_only_reports_root_bypasses(tmp_path: Path) -> None:
    engineering, workspace = _workspace(tmp_path)
    now = datetime(2026, 8, 31, tzinfo=UTC)
    success = workspace / "build" / "success"
    old_failure = workspace / "temp" / "old-failure"
    recent_failures = [workspace / "temp" / f"failure-{index}" for index in range(3)]
    _lease(success, created_at=now - timedelta(minutes=1), state="completed-success", kind="build")
    _lease(old_failure, created_at=now - timedelta(days=4), state="retained-failure", kind="old")
    for index, root in enumerate(recent_failures):
        _lease(
            root,
            created_at=now - timedelta(hours=index + 1),
            state="retained-failure",
            kind="same-kind",
        )
    bypass = engineering / "temp-manual-probe"
    bypass.mkdir()

    plan = workspace_cleanup.create_plan(workspace_root=workspace, now=now)

    planned = {Path(entry["path"]) for entry in plan["entries"]}
    assert success.resolve() in planned
    assert old_failure.resolve() in planned
    assert recent_failures[2].resolve() in planned
    assert recent_failures[0].resolve() not in planned
    assert recent_failures[1].resolve() not in planned
    assert bypass.resolve() not in planned
    assert plan["observations"]["rootTempBypasses"] == [
        {
            "path": str(bypass.resolve()),
            "isDirectory": True,
            "isReparse": False,
            "rootMtimeNs": bypass.stat().st_mtime_ns,
            "reportedOnly": True,
        }
    ]


def test_explicit_plan_can_include_managed_and_reported_bypass_targets(tmp_path: Path) -> None:
    engineering, workspace = _workspace(tmp_path)
    managed = workspace / "temp" / "old-probe"
    bypass = engineering / "temp-old-probe"
    managed.mkdir()
    bypass.mkdir()

    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(managed, bypass),
        reason="superseded scratch",
    )

    assert [entry["source"] for entry in plan["entries"]] == ["explicit", "explicit-bypass"]
    assert {Path(entry["path"]) for entry in plan["entries"]} == {managed.resolve(), bypass.resolve()}


def test_apply_requires_a_saved_unchanged_plan_and_preflights_all_entries(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    first = workspace / "temp" / "first"
    second = workspace / "temp" / "second"
    first.mkdir()
    second.mkdir()
    (first / "payload.txt").write_text("first", encoding="utf-8")
    (second / "payload.txt").write_text("second", encoding="utf-8")
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(first, second),
        reason="test scratch",
    )
    plan_path = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "plan.json")
    (second / "payload.txt").write_text("changed", encoding="utf-8")

    with pytest.raises(workspace_cleanup.HousekeepingError, match="target_identity_changed"):
        workspace_cleanup.apply_saved_plan(plan_path, workspace_root=workspace)

    assert first.is_dir()
    assert second.is_dir()


def test_apply_rejects_same_content_directory_replacement(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "replaceable"
    target.mkdir()
    payload = target / "payload.txt"
    payload.write_text("same bytes", encoding="utf-8")
    target_mtime = target.stat().st_mtime_ns
    payload_mtime = payload.stat().st_mtime_ns
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(target,),
        reason="test scratch",
    )
    plan_path = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "plan.json")

    shutil.rmtree(target)
    target.mkdir()
    payload = target / "payload.txt"
    payload.write_text("same bytes", encoding="utf-8")
    os.utime(payload, ns=(payload_mtime, payload_mtime))
    os.utime(target, ns=(target_mtime, target_mtime))

    with pytest.raises(workspace_cleanup.HousekeepingError, match="target_identity_changed"):
        workspace_cleanup.apply_saved_plan(plan_path, workspace_root=workspace)

    assert target.is_dir()


def test_saved_plan_accepts_directory_size_drift(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "directory-size-drift"
    child = target / "child"
    child.mkdir(parents=True)
    (child / "payload.txt").write_text("unchanged bytes", encoding="utf-8")
    original_lstat = os.lstat
    reported_size = 4096

    def lstat_with_directory_size(path: str | os.PathLike[str], *, dir_fd: int | None = None) -> os.stat_result:
        metadata = original_lstat(path, dir_fd=dir_fd)
        if workspace_cleanup._logical_path(path) not in {target, child}:
            return metadata
        fields = {name: getattr(metadata, name) for name in dir(metadata) if name.startswith("st_")}
        fields["st_size"] = reported_size
        return cast(os.stat_result, SimpleNamespace(**fields))

    monkeypatch.setattr(os, "lstat", lstat_with_directory_size)
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(target,),
        reason="directory size drift scratch",
    )
    plan_path = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "plan.json")
    reported_size = 0

    result = workspace_cleanup.apply_saved_plan(plan_path, workspace_root=workspace)

    assert result["removed"] == [str(target.resolve())]
    assert result["removedBytes"] == len("unchanged bytes")
    assert not target.exists()


def test_saved_plan_applies_after_per_target_revalidation(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "disposable"
    target.mkdir()
    (target / "payload.txt").write_text("payload", encoding="utf-8")
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(target,),
        reason="test scratch",
        disposition="delete",
    )
    plan_path = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "plan.json")

    result = workspace_cleanup.apply_saved_plan(plan_path, workspace_root=workspace)

    assert result["removed"] == [str(target.resolve())]
    assert result["removedEntries"] == [{"path": str(target.resolve()), "bytes": len("payload")}]
    assert result["removedBytes"] == len("payload")
    assert not target.exists()
    assert plan_path.is_file()


def test_saved_plan_handles_an_extended_length_tree(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "long-tree"
    target.mkdir()
    deep = target
    while len(str(deep / "payload.bin")) < 300:
        deep /= "long-path-segment"
    os.makedirs(workspace_cleanup._windows_extended_path(deep))
    payload = deep / "payload.bin"
    with open(workspace_cleanup._windows_extended_path(payload), "wb") as stream:
        stream.write(b"extended")

    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(target,),
        reason="extended length scratch",
        disposition="delete",
    )
    plan_path = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "long-tree-plan.json")

    result = workspace_cleanup.apply_saved_plan(plan_path, workspace_root=workspace)

    assert result["removed"] == [str(target.resolve())]
    assert result["removedBytes"] == len(b"extended")
    assert not target.exists()


def test_leased_runtime_treats_nested_lease_named_fixtures_as_payload(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "leased-runtime"
    _lease(
        target,
        created_at=datetime(2026, 8, 31, tzinfo=UTC),
        state="retained-failure",
    )
    fixture_marker = target / "test-fixture" / workspace_cleanup.LEASE_NAME
    fixture_marker.parent.mkdir()
    fixture_marker.write_text('{"owner":"foreign-test-fixture"}\n', encoding="utf-8")

    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(target,),
        reason="completed leased runtime",
    )

    assert [lease["path"] for lease in plan["entries"][0]["identity"]["leases"]] == [workspace_cleanup.LEASE_NAME]


def test_explicit_plan_applies_retention_only_to_eligible_runs(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    now = datetime.now(UTC)
    success = workspace / "temp" / "success"
    manual = workspace / "temp" / "manual"
    failures = [workspace / "temp" / f"failure-{index}" for index in range(3)]
    _lease(success, created_at=now, state="completed-success", kind="qa")
    _lease(manual, created_at=now - timedelta(days=30), state="retained-manual", kind="qa-manual")
    for index, root in enumerate(failures):
        _lease(
            root,
            created_at=now - timedelta(hours=index + 1),
            state="retained-failure",
            kind="qa-failure",
        )

    plan = workspace_cleanup.create_plan(workspace_root=workspace)
    assert {Path(entry["path"]) for entry in plan["entries"]} == {success, failures[2]}
    saved = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "retention.json")
    workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)

    assert not success.exists()
    assert manual.is_dir()
    assert failures[0].is_dir()
    assert failures[1].is_dir()
    assert not failures[2].exists()
    records = list((workspace / "diagnostics").glob("*.progress.json"))
    assert len(records) == 1 and records[0].name.endswith(".progress.json")
    progress = json.loads(records[0].read_text(encoding="utf-8"))
    assert progress["pending"] is None
    assert len(progress["completed"]) == 2


def test_plan_content_tampering_is_rejected(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "disposable"
    target.mkdir()
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(target,),
        reason="test scratch",
    )
    plan_path = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "plan.json")
    payload = json.loads(plan_path.read_text(encoding="utf-8"))
    payload["entries"][0]["reason"] = "tampered"
    plan_path.write_text(json.dumps(payload), encoding="utf-8")

    with pytest.raises(workspace_cleanup.HousekeepingError, match="plan_fingerprint_mismatch"):
        workspace_cleanup.apply_saved_plan(plan_path, workspace_root=workspace)

    assert target.is_dir()


def test_live_lease_blocks_explicit_plan(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "live"
    _lease(
        target,
        created_at=datetime(2026, 8, 31, tzinfo=UTC),
        state="retained-failure",
        pid=4321,
    )
    monkeypatch.setattr(workspace_cleanup, "_process_alive", lambda pid: pid == 4321)

    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup.create_plan(
            workspace_root=workspace,
            explicit_targets=(target,),
            reason="must not delete live lease",
        )


def test_protected_and_repository_targets_are_not_normal_housekeeping(tmp_path: Path) -> None:
    engineering, workspace = _workspace(tmp_path)
    acceptance = workspace / "acceptance" / "receipt"
    acceptance.mkdir()
    repository = engineering / "repos" / "docwen"
    dependency = repository / ".venv"
    dependency.mkdir()

    with pytest.raises(workspace_cleanup.HousekeepingError, match="protected_target"):
        workspace_cleanup.create_plan(
            workspace_root=workspace,
            explicit_targets=(acceptance,),
            reason="forbidden",
        )
    with pytest.raises(workspace_cleanup.HousekeepingError, match="repository_target_requires_clean_deps"):
        workspace_cleanup.create_plan(
            workspace_root=workspace,
            explicit_targets=(repository,),
            reason="forbidden",
        )

    (repository / ".git").mkdir()
    with pytest.raises(workspace_cleanup.HousekeepingError, match="unregistered_repository_dependency"):
        workspace_cleanup.create_plan(workspace_root=workspace, clean_dependency_targets=(dependency,))
    (workspace / "workspace.json").write_text(
        json.dumps({"schema": "docwen.workspace.v1", "repositories": ["repos/docwen"]})
    )
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        clean_dependency_targets=(dependency,),
    )
    assert plan["entries"][0]["source"] == "clean-deps"
    assert plan["entries"][0]["path"] == str(dependency.resolve())

    with pytest.raises(workspace_cleanup.HousekeepingError, match="clean_deps_name_required"):
        workspace_cleanup.create_plan(
            workspace_root=workspace,
            clean_dependency_targets=(repository / "src",),
        )


def test_dependency_plans_bind_registered_checkout_and_recheck_membership(tmp_path: Path) -> None:
    engineering = tmp_path.resolve()
    core, openclaw, dsh = [engineering / "repos" / name for name in ("docwen", "docwen-openclaw", "docwen-dsh")]
    for repository in (core, openclaw, dsh):
        (repository / ".git").mkdir(parents=True)
    workspace = workspace_root.initialize_workspace(engineering / "runtime", [core, openclaw])
    valid = openclaw / "packages" / "app" / "node_modules"
    foreign = dsh / "node_modules"
    for path in (valid, foreign):
        path.mkdir(parents=True)
    with pytest.raises(workspace_cleanup.HousekeepingError, match="unregistered_repository_dependency"):
        workspace_cleanup.create_plan(workspace_root=workspace, clean_dependency_targets=[valid, foreign])
    plan = workspace_cleanup.create_plan(workspace_root=workspace, clean_dependency_targets=[valid])
    (entry,) = plan["entries"]
    assert entry["allowedBoundary"] == str(openclaw)
    workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    checkout_marker = openclaw / ".git"
    checkout_marker.rename(openclaw / "missing-checkout")
    with pytest.raises(workspace_cleanup.HousekeepingError, match="repository_checkout_required"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    (openclaw / "missing-checkout").rename(checkout_marker)
    (workspace / "workspace.json").write_text(
        json.dumps({"schema": "docwen.workspace.v2", "repositories": ["repos/docwen"]})
    )
    with pytest.raises(workspace_cleanup.HousekeepingError, match="unregistered_repository_dependency"):
        workspace_cleanup._revalidate_entry(entry, workspace=workspace)
    assert valid.is_dir() and foreign.is_dir()


def test_managed_dependency_requires_explicit_clean_deps_and_is_not_auto_planned(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    dependency = workspace / "temp" / "probe" / "node_modules"
    _lease(
        dependency,
        created_at=datetime(2020, 1, 1, tzinfo=UTC),
        state="completed-success",
        kind="dependency-probe",
    )

    default_plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        now=datetime(2026, 8, 31, tzinfo=UTC),
    )

    assert all(Path(entry["path"]) != dependency.resolve() for entry in default_plan["entries"])
    assert any(
        item["path"] == str(dependency.resolve()) and item["reason"] == "dependency_target_requires_clean_deps"
        for item in default_plan["observations"]["skipped"]
    )
    with pytest.raises(workspace_cleanup.HousekeepingError, match="dependency_target_requires_clean_deps"):
        workspace_cleanup.create_plan(
            workspace_root=workspace,
            explicit_targets=(dependency,),
            reason="not sufficient",
        )

    explicit_plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        clean_dependency_targets=(dependency,),
    )
    assert explicit_plan["entries"][0]["source"] == "clean-deps"


def test_reparse_target_outside_planned_root_is_rejected(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "linked"
    outside = workspace / "temp" / "outside"
    now = datetime.now(UTC)
    _lease(target, created_at=now - timedelta(days=4), state="retained-cleanup-failure")
    outside.mkdir()
    link = target / "escape"
    try:
        os.symlink(outside, link, target_is_directory=True)
    except (NotImplementedError, OSError) as error:
        if os.name != "nt":
            pytest.skip(f"directory symlink unavailable: {error}")
        junction = subprocess.run(
            ["cmd.exe", "/d", "/c", "mklink", "/J", str(link), str(outside)],
            check=False,
            capture_output=True,
            text=True,
        )
        if junction.returncode != 0:
            pytest.skip(f"directory junction unavailable: {junction.stderr or junction.stdout}")

    with pytest.raises(workspace_cleanup.HousekeepingError, match="reparse_target_outside_target"):
        workspace_cleanup.create_plan(
            workspace_root=workspace,
            explicit_targets=(target,),
            reason="unsafe link",
        )

    safe = workspace / "temp" / "safe-success"
    _lease(safe, created_at=now, state="completed-success")
    plan = workspace_cleanup.create_plan(workspace_root=workspace, now=now)
    assert [entry["path"] for entry in plan["entries"]] == [str(safe.resolve())]
    assert any(
        item["path"] == str(target.resolve()) and "reparse_target_outside_target" in item["reason"]
        for item in plan["observations"]["skipped"]
    )
    assert target.is_dir() and outside.is_dir() and link.is_dir()


def test_plan_must_be_saved_under_workspace_diagnostics(tmp_path: Path) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "disposable"
    target.mkdir()
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace,
        explicit_targets=(target,),
        reason="test scratch",
    )

    with pytest.raises(workspace_cleanup.HousekeepingError, match="plan_path_must_be_under_diagnostics"):
        workspace_cleanup.save_plan(plan, tmp_path / "plan.json")


def test_cli_separates_saved_plan_generation_from_apply(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "cli-disposable"
    target.mkdir()
    (target / "payload.txt").write_text("payload", encoding="utf-8")
    plan_path = workspace / "diagnostics" / "cli-plan.json"

    assert (
        workspace_cleanup.main(
            [
                "--workspace-root",
                str(workspace),
                "--target",
                str(target),
                "--reason",
                "cli test scratch",
                "--plan-output",
                str(plan_path),
            ]
        )
        == 0
    )
    preview = json.loads(capsys.readouterr().out)
    assert preview["savedPlanPath"] == str(plan_path.resolve())
    assert target.is_dir()

    assert (
        workspace_cleanup.main(
            [
                "--workspace-root",
                str(workspace),
                "--apply-plan",
                str(plan_path),
            ]
        )
        == 0
    )
    applied = json.loads(capsys.readouterr().out)
    assert applied["removed"] == [str(target.resolve())]
    assert applied["removedBytes"] == len("payload")
    assert not target.exists()


def test_process_birth_is_bound_to_plan_and_rechecked_before_cleanup(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _, workspace = _workspace(tmp_path)
    target = workspace / "temp" / "reused-pid"
    _lease(target, created_at=datetime.now(UTC), state="completed-success", pid=4321)
    marker = target / workspace_cleanup.LEASE_NAME
    payload = json.loads(marker.read_text(encoding="utf-8"))
    identity = "windows-filetime:0000000000000001"
    payload["processIdentity"] = identity
    marker.write_text(json.dumps(payload), encoding="utf-8")
    monkeypatch.setattr(
        process_identity,
        "observe",
        lambda pid: process_identity.ProcessObservation(True, "windows-filetime:0000000000000002"),
    )
    plan = workspace_cleanup.create_plan(
        workspace_root=workspace, explicit_targets=(target,), reason="reuse regression"
    )
    assert plan["entries"][0]["identity"]["leases"][0]["processIdentity"] == identity
    saved = workspace_cleanup.save_plan(plan, workspace / "diagnostics" / "birth-plan.json")
    monkeypatch.setattr(process_identity, "observe", lambda pid: process_identity.ProcessObservation(True, identity))
    with pytest.raises(workspace_cleanup.HousekeepingError, match="lease_process_alive"):
        workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
    assert target.is_dir()
    monkeypatch.setattr(
        process_identity,
        "observe",
        lambda pid: process_identity.ProcessObservation(True, "windows-filetime:0000000000000002"),
    )
    workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
    assert not target.exists()
