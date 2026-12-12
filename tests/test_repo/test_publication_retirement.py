"""Only an exact, fully read-back publication can produce a retirement plan."""

from __future__ import annotations

import hashlib
import io
import json
import os
import shutil
from pathlib import Path

import pytest
from scripts.release import publication_contract as contract
from tests.test_repo.test_publication_client import assembled, prepared  # noqa: F401
from tools import workspace_cleanup
from tools.workspace_root import initialize_workspace

pytestmark = pytest.mark.unit
ARTIFACT = {"expected_artifact_id": 124, "expected_artifact_digest": "sha256:" + "b" * 64}
ACCEPTANCE = {"acceptanceArtifactId": 80, "acceptanceArtifactDigest": "sha256:" + "c" * 64}
CREATED = {**ACCEPTANCE, "creationBasis": "created"}
MISSING = object()
READBACK_CASES = {
    "created": CREATED,
    "observed-bound": ACCEPTANCE,
    "missing-download": {"downloadAccess": MISSING},
    "authenticated": {"downloadAccess": "authenticated"},
    "missing-creation": {"draftCreationId": MISSING},
    "malformed-creation": {"draftCreationId": "A" * 32},
    "missing-basis": {"creationBasis": MISSING},
    "unknown-basis": {"creationBasis": "inferred"},
    "created-unbound": {"creationBasis": "created"},
    "observed-id-only": {"acceptanceArtifactId": ACCEPTANCE["acceptanceArtifactId"]},
    "observed-digest-only": {"acceptanceArtifactDigest": ACCEPTANCE["acceptanceArtifactDigest"]},
    "observed-null-binding": {"acceptanceArtifactId": None, "acceptanceArtifactDigest": None},
    "acceptance-boolean": {**CREATED, "acceptanceArtifactId": True},
    "acceptance-zero": {**CREATED, "acceptanceArtifactId": 0},
    "acceptance-bad-digest": {**CREATED, "acceptanceArtifactDigest": "sha256:" + "C" * 64},
    "acceptance-candidate-id": {**CREATED, "acceptanceArtifactId": ARTIFACT["expected_artifact_id"]},
    "acceptance-candidate-digest": {**CREATED, "acceptanceArtifactDigest": ARTIFACT["expected_artifact_digest"]},
}


class NativeGuard:
    """The real catalog and process observation live in the private owner tests."""

    def __init__(self, held, on_request=None):
        self.held = held
        self.on_request = on_request
        self.stdin = io.BytesIO()
        self.returncode = None

    @property
    def stdout(self):
        request = self.stdin.getvalue().rstrip(b"\n")
        assert json.loads(request)["artifactId"] == ARTIFACT["expected_artifact_id"]
        if self.on_request:
            self.on_request()
            self.on_request = None
        token = hashlib.sha256(request).hexdigest().encode("ascii")
        return io.BytesIO(b"held " + token + b"\n" if self.held else b"")

    def __enter__(self):
        return self

    def __exit__(self, *_):
        self.stdin.close()

    def poll(self):
        return self.returncode

    def kill(self):
        self.returncode = 1

    def wait(self, **_):
        self.returncode = 0


@pytest.mark.parametrize(
    "fault",
    [
        "none",
        *READBACK_CASES,
        "acceptance-producer-id",
        "acceptance-producer-digest",
        "missing-id",
        "duplicate-id",
        "zero-release",
        "extra",
        "manifest",
        "package",
        "no-owner",
        "active",
        "active-apply",
        "lease",
        "recovery",
        "recovery-apply",
        "lease-apply",
        "prior-journal",
        "owner-change",
        "artifact-id",
        "artifact-digest",
        "missing-artifact-id",
        "missing-artifact-digest",
        "missing-pending",
        "wrong-stage",
        "blocked-apply",
        "nested-interruption",
        "nested-interruption-tmp",
        "malformed-id",
        "handshake-extra",
        "handshake-lease",
        "handshake-target",
        "handshake-receipt",
        "handshake-hardlink",
    ],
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
        "artifactId": ARTIFACT["expected_artifact_id"],
        "artifactDigest": ARTIFACT["expected_artifact_digest"],
        "repository": manifest["repository"],
        "sourceCommit": manifest["sourceCommit"],
        "version": manifest["version"],
        "manifestSha256": contract.file_identity(target / "candidate.json")["sha256"],
        "releaseId": 45,
        "provenance": "verified",
        "pending": None,
        "stage": "verified",
        "downloadAccess": "anonymous",
        "draftCreationId": "1a" * 16,
        "creationBasis": "observed",
        "releaseUrl": f"https://github.com/{manifest['repository']}/releases/tag/{manifest['version']}",
        "assets": assets,
    }
    client = manifest["client"]["asset"]
    if fault in READBACK_CASES:
        for field, value in READBACK_CASES[fault].items():
            if value is MISSING:
                del state[field]
            else:
                state[field] = value
    elif fault in {"acceptance-producer-id", "acceptance-producer-digest"}:
        producer = manifest["client"]["producer"]
        state.update(CREATED)
        if fault == "acceptance-producer-id":
            state["acceptanceArtifactId"] = producer["artifactId"]
        else:
            state["acceptanceArtifactDigest"] = producer["artifactDigest"]
    elif fault == "missing-id":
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
    elif fault == "artifact-id":
        state["artifactId"] += 1
    elif fault == "artifact-digest":
        state["artifactDigest"] = "sha256:" + "d" * 64
    elif fault == "malformed-id":
        state["artifactId"] = True
    elif fault == "missing-artifact-id":
        del state["artifactId"]
    elif fault == "missing-artifact-digest":
        del state["artifactDigest"]
    elif fault == "missing-pending":
        del state["pending"]
    elif fault == "wrong-stage":
        state["stage"] = "candidate-verified"
    receipt.write_text(json.dumps(state), encoding="utf-8")
    script = tmp_path / "native-test.mjs"
    script.write_text("// owner", encoding="ascii")
    monkeypatch.delenv("DOCWEN_PUBLICATION_GUARD", raising=False)
    if fault != "no-owner":
        monkeypatch.setenv("DOCWEN_PUBLICATION_GUARD", str(script))
    held = fault != "active"
    guards = []

    def during_handshake():
        if fault == "handshake-extra":
            (target / "foreign").write_bytes(b"do not remove")
        elif fault == "handshake-lease":
            (target / workspace_cleanup.LEASE_NAME).write_text("{}")
        elif fault == "handshake-target":
            original = target.rename(tmp_path / "original-candidate")
            shutil.copytree(original, target)
        elif fault == "handshake-receipt":
            original = receipt.rename(tmp_path / "original-receipt.json")
            shutil.copy2(original, receipt)
        elif fault == "handshake-hardlink":
            os.link(receipt, tmp_path / "other-receipt.json")

    def acquire(*args, **kwargs):
        guard = NativeGuard(held, during_handshake if guards else None)
        guards.append(guard)
        return guard

    monkeypatch.setattr(workspace_cleanup.subprocess, "Popen", acquire)
    recovery = target.with_name(target.name + ".recovery.json")
    lease = target.parent / workspace_cleanup.LEASE_NAME
    if fault == "lease":
        lease.write_text("{}")
    if fault == "recovery":
        recovery.write_text("{}")
    if fault == "prior-journal":
        (workspace / "diagnostics" / "old.progress.json").write_text(
            json.dumps({"schema": "docwen.housekeeping-progress.v1", "pending": {"path": str(target)}})
        )
    success = {"none", "created", "observed-bound"}
    if not fault.startswith("handshake-") and fault not in {
        *success,
        "active-apply",
        "lease-apply",
        "owner-change",
        "recovery-apply",
        "blocked-apply",
        "nested-interruption",
        "nested-interruption-tmp",
    }:
        with pytest.raises(workspace_cleanup.HousekeepingError):
            workspace_cleanup.plan_published_candidate(target, receipt, **ARTIFACT)
    else:
        saved = workspace_cleanup.plan_published_candidate(target, receipt, **ARTIFACT)
        assert saved is not None and len(guards) == 1 and guards[0].stdin.closed
        if fault in success:
            return
        if fault == "active-apply":
            held = False
        if fault == "lease-apply":
            lease.write_text("{}")
        if fault == "owner-change":
            script.write_text("// changed", encoding="ascii")
        if fault == "recovery-apply":
            recovery.write_text("{}")
        if fault == "blocked-apply" or fault.startswith("nested-interruption"):
            if fault.startswith("nested-interruption"):
                nested = workspace / "diagnostics" / "nested" / "review"
                nested.mkdir(parents=True)
                sibling = saved
                saved = workspace_cleanup.save_plan(
                    workspace_cleanup.load_plan(sibling, workspace_root=workspace), nested / "run.json"
                )

            def stop_before_disposition(*args, **kwargs):
                assert len(guards) == 2 and not guards[-1].stdin.closed
                raise OSError("synthetic stop before disposition")

            if os.name == "nt":
                from tools import recycle

                monkeypatch.setattr(recycle, "recycle_directory", stop_before_disposition)
            else:
                monkeypatch.setattr(shutil, "rmtree", stop_before_disposition)
            with pytest.raises(OSError, match="synthetic stop"):
                workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
            assert guards[-1].stdin.closed
            if fault.startswith("nested-interruption"):
                progress = saved.with_suffix(".progress.json")
                if fault.endswith("-tmp"):
                    progress = progress.rename(progress.with_suffix(".json.tmp"))
                original = progress.read_bytes()
                assert json.loads(original)["pending"]["path"] == str(target)
                with pytest.raises(workspace_cleanup.HousekeepingError, match="publication_recovery_pending"):
                    workspace_cleanup.plan_published_candidate(target, receipt, **ARTIFACT)
                with pytest.raises(workspace_cleanup.HousekeepingError, match="publication_recovery_pending"):
                    workspace_cleanup.apply_saved_plan(sibling, workspace_root=workspace)
                assert progress.read_bytes() == original
                assert not sibling.with_suffix(".progress.json").exists()
                assert len(guards) == 2
        else:
            if fault.startswith("handshake-"):
                monkeypatch.setattr(
                    workspace_cleanup.ApplyJournal, "begin", lambda *_: pytest.fail("unsafe journal begin")
                )
            with pytest.raises(workspace_cleanup.HousekeepingError):
                workspace_cleanup.apply_saved_plan(saved, workspace_root=workspace)
            if fault.startswith("handshake-"):
                assert len(guards) == 2 and guards[-1].stdin.closed and guards[-1].on_request is None
            assert not saved.with_suffix(".progress.json").exists()
    assert target.exists() and receipt.exists()
