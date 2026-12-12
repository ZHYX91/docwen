"""Only an exact, fully read-back publication can produce a retirement plan."""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import pytest
from scripts.release import publication_contract as contract
from tests.test_repo.test_publication_client import assembled, prepared  # noqa: F401
from tools import workspace_cleanup
from tools.workspace_root import initialize_workspace

pytestmark = pytest.mark.unit


@pytest.mark.parametrize(
    "fault", ["none", "missing-id", "duplicate-id", "zero-release", "extra", "manifest", "package"]
)
def test_verified_client_retirement(tmp_path: Path, monkeypatch, request, fault):
    source, output, manifest = request.getfixturevalue("assembled")
    monkeypatch.setattr(contract, "SOURCE_ROOT", source)
    workspace = initialize_workspace(tmp_path / "runtime", [])
    target = workspace / "artifacts" / "client-candidate"
    shutil.copytree(output, target)
    receipt = workspace / "acceptance" / "release.json"
    receipt.parent.mkdir(exist_ok=True)
    assets = {
        name: {"id": index, **identity}
        for index, (name, identity) in enumerate(contract.publication_assets(target, manifest).items(), 1)
    }
    state = {
        "schema": "docwen-publication-progress-v1",
        "repository": manifest["repository"],
        "sourceCommit": manifest["sourceCommit"],
        "version": manifest["version"],
        "manifestSha256": contract.file_identity(target / "candidate.json")["sha256"],
        "releaseId": 45,
        "provenance": "verified",
        "pending": None,
        "stage": "verified",
        "assets": assets,
    }
    client = manifest["client"]["asset"]
    if fault == "missing-id":
        del assets[client]["id"]
    elif fault == "duplicate-id":
        assets[client]["id"] = assets[contract.CHECKSUM_NAME]["id"]
    elif fault == "zero-release":
        state["releaseId"] = 0
    elif fault == "extra":
        (target / "foreign").write_bytes(b"foreign")
    elif fault == "manifest":
        (target / "candidate.json").write_bytes(b"{}")
    elif fault == "package":
        (target / client).write_bytes(b"wrong bytes")
    receipt.write_text(json.dumps(state), encoding="utf-8")
    if fault == "none":
        assert workspace_cleanup.plan_published_candidate(target, receipt) is not None
    else:
        with pytest.raises(workspace_cleanup.HousekeepingError):
            workspace_cleanup.plan_published_candidate(target, receipt)
    assert target.exists()
