"""Dependency cleanup planning and checkout membership."""

from __future__ import annotations

import json
from datetime import UTC, datetime
from pathlib import Path

import pytest
from tests.support.housekeeping import create_lease as _lease
from tests.support.housekeeping import create_workspace as _workspace
from tools import workspace_cleanup, workspace_root

pytestmark = pytest.mark.unit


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
