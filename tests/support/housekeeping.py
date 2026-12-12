"""Synthetic workspaces and run leases for housekeeping tests."""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

from tools import workspace_cleanup, workspace_root


def create_workspace(tmp_path: Path) -> tuple[Path, Path]:
    engineering = tmp_path / "DocWen-Workspace"
    workspace = engineering / ".workspace"
    workspace.mkdir(parents=True)
    (workspace / "README.md").write_text("# DocWen 本地工作区\n", encoding="utf-8")
    for name in workspace_root._GOVERNANCE_DIRECTORIES:
        (workspace / name).mkdir()
    (engineering / "repos" / "docwen").mkdir(parents=True)
    return engineering, workspace


def create_lease(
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
