"""Synthetic maintainer, native evidence and attestation fixtures. No external requests."""

from __future__ import annotations

import copy
import hashlib
import json
import subprocess
import sys
from pathlib import Path

import pytest
import yaml
from scripts.release import publication
from scripts.release import publication_acceptance as gate
from scripts.release import publication_acceptance_workflow as workflow
from scripts.release import publication_contract as contract
from scripts.release.publication_contract import PublicationError, canonical_json
from scripts.release.publication_session import ReleaseSession
from tests.support.publication import COMMIT, REPOSITORY, VERSION, candidate
from tests.test_repo.test_publication_client import ClientGitHub, digest, prepared, zip_bytes  # noqa: F401

pytestmark = pytest.mark.contract


class AdmissionGitHub(ClientGitHub):
    def __init__(self, output, manifest, source):
        super().__init__(output, manifest)
        self.source = source
        self.directory = output
        self.run["head_branch"] = manifest["origin"]["sourceRef"].split("/", 2)[-1]
        actor = {"login": "maintainer", "id": 123, "type": "User"}
        self.permission = {"role_name": "maintain", "user": actor}
        self.signer = {
            "id": 70,
            "run_attempt": 1,
            "event": "workflow_dispatch",
            "status": "completed",
            "conclusion": "success",
            "repository": {"full_name": REPOSITORY},
            "head_repository": {"full_name": REPOSITORY},
            "head_branch": "main",
            "path": gate.WORKFLOW,
            "head_sha": "c" * 40,
            "actor": actor,
            "triggering_actor": actor,
        }
        self.job = {"name": gate.JOB, "conclusion": "success"}
        self.signing_uri = f"https://github.com/{REPOSITORY}/actions/runs/70/attempts/1"
        self.signed = True
        self.signed_subjects = []
        self.api_downloads = []
        platforms, requirements_sha = gate.requirements(source, COMMIT)
        results = {
            name: {
                "status": "passed",
                "nativeCloseout": "confirmed",
                "scenarios": {
                    key: {"status": "passed", "receiptSha256": hashlib.sha256((name + key).encode()).hexdigest()}
                    for key in required
                },
            }
            for name, required in platforms.items()
        }
        self.declaration = {
            "schema": "docwen-native-declaration-v1",
            "repository": REPOSITORY,
            "sourceCommit": COMMIT,
            "sourceTree": manifest["client"]["sourceTree"],
            "version": VERSION,
            "clientVersion": manifest["client"]["version"],
            "artifactId": 20,
            "artifactDigest": self.artifact["digest"],
            "manifestSha256": contract.file_identity(output / "candidate.json")["sha256"],
            "requirementsSha256": requirements_sha,
            "assets": copy.deepcopy(manifest["assets"]),
            "results": results,
        }
        self.origin = gate.workflow_origin(self, 70, 1, completed=True)
        self.bind_declaration()

    def bind_declaration(self):
        record = {"schema": "docwen-candidate-acceptance-v1", "origin": self.origin, "declaration": self.declaration}
        self.raw = canonical_json(record)
        self.archives[80] = zip_bytes({gate.RECORD: self.raw})
        self.acceptance = {
            "id": 80,
            "name": "docwen-acceptance-70-1",
            "workflow_run": {"id": 70, "head_sha": self.signer["head_sha"]},
            "digest": digest(self.archives[80]),
            "expired": False,
            "size_in_bytes": len(self.archives[80]),
        }
        self.args = {
            "repository": REPOSITORY,
            "version": VERSION,
            "commit": COMMIT,
            "artifact_id": 20,
            "artifact_digest": self.artifact["digest"],
            "acceptance_artifact_id": 80,
            "acceptance_artifact_digest": self.acceptance["digest"],
        }

    def get(self, path, *, allow_missing=False):
        if path == f"/repos/{REPOSITORY}":
            return {"full_name": REPOSITORY, "default_branch": "main"}
        if "/collaborators/" in path:
            return self.permission
        if "/actions/artifacts?name=docwen-publish-claim-20-0&" in path:
            return {
                "total_count": 1,
                "artifacts": [
                    {
                        "id": 91,
                        "name": "docwen-publish-claim-20-0",
                        "expired": False,
                        "workflow_run": {"id": 90},
                    }
                ],
            }
        if path.endswith("/artifacts/80"):
            return self.acceptance
        if "/runs/70/" in path:
            if "/jobs?" in path:
                return {"total_count": 1, "jobs": [self.job]}
            return self.signer
        return super().get(path, allow_missing=allow_missing)

    def execute(self, args, **kwargs):
        if args[:2] == ["gh", "api"]:
            id_ = int(args[2].split("/")[-2])
            self.api_downloads.append(id_)
            content = self.archives[id_]
            if "stdout" in kwargs:
                kwargs["stdout"].write(content)
            return subprocess.CompletedProcess(args, 0, stdout=content, stderr=b"")
        assert args[:3] == ["gh", "attestation", "verify"]
        path = Path(args[3])
        assert "--deny-self-hosted-runners" in args
        assert args[args.index("--repo") + 1] == REPOSITORY
        if path.name == gate.RECORD:
            assert path.read_bytes() == self.raw
            assert args[args.index("--signer-workflow") + 1] == f"{REPOSITORY}/{gate.WORKFLOW}"
            assert args[args.index("--source-ref") + 1] == "refs/heads/main"
            assert args[args.index("--source-digest") + 1] == self.signer["head_sha"]
            data = [{"verificationResult": {"signature": {"certificate": {"runInvocationURI": self.signing_uri}}}}]
            self.signed_subjects.append(path.name)
            return subprocess.CompletedProcess(args, int(not self.signed), stdout=json.dumps(data).encode())
        assert (
            args[args.index("--source-ref") + 1]
            == f"refs/{'heads' if self.run['head_branch'] != VERSION else 'tags'}/{self.run['head_branch']}"
        )
        assert args[args.index("--source-digest") + 1] == COMMIT
        assert args[args.index("--signer-workflow") + 1] == f"{REPOSITORY}/.github/workflows/release.yml"
        self.provenance.append(path.name)
        return subprocess.CompletedProcess(args, 0, stdout="", stderr="")


def admitted(preparation, monkeypatch, *, source_ref=None):
    source, builds, output, opts, _ = preparation
    if source_ref:
        opts["source_ref"] = source_ref
    manifest = contract.assemble(builds, output, **opts)
    policy = (contract.SOURCE_ROOT / gate.REQUIREMENTS).read_bytes()
    monkeypatch.setattr(contract, "SOURCE_ROOT", source)
    monkeypatch.setattr(gate, "_read_policy", lambda root, commit: policy)
    api = AdmissionGitHub(output, manifest, source)
    monkeypatch.setattr(publication, "GitHub", lambda _: api)
    monkeypatch.setattr(publication.subprocess, "run", api.execute)
    return api


@pytest.fixture
def admission(request, monkeypatch):
    return admitted(request.getfixturevalue("prepared"), monkeypatch)


@pytest.mark.parametrize(
    "fault",
    [
        "missing",
        "digest",
        "swapped",
        "expired",
        "tampered",
        "wrong-run",
        "fork",
        "branch",
        "actor",
        "attempt",
        "job",
        "workflow",
        "unsigned",
        "certificate",
        "platform",
        "scenario",
        "skipped",
        "failed",
        "closeout",
        "receipt",
        "requirements",
        "manifest",
        "client",
        "bytes",
        "tree",
        "check-only",
        "drift",
    ],
)
def test_no_remote_writes_before_full_native_admission(admission, tmp_path, fault):
    api = admission
    declaration = api.declaration
    mac = declaration["results"]["macos"]
    if fault == "platform":
        del declaration["results"]["linux"]
    elif fault == "scenario":
        del mac["scenarios"]["gui"]
    elif fault == "skipped":
        mac["scenarios"]["cli"]["status"] = "skipped"
    elif fault == "failed":
        mac["status"] = "failed"
    elif fault == "closeout":
        mac["nativeCloseout"] = "pending"
    elif fault == "receipt":
        mac["scenarios"]["cli"]["receiptSha256"] = "missing"
    elif fault == "requirements":
        declaration["requirementsSha256"] = "f" * 64
    elif fault == "manifest":
        declaration["manifestSha256"] = "f" * 64
    elif fault == "client":
        declaration["clientVersion"] = VERSION
    elif fault == "bytes":
        declaration["assets"]["DocWen-windows-x64.zip"]["bytes"] += 1
    elif fault == "tree":
        declaration["sourceTree"] = "d" * 40
    elif fault == "check-only":
        api.declaration = {"stage": "candidate-verified", "passed": True}
    api.bind_declaration()
    if fault == "missing":
        del api.args["acceptance_artifact_id"]
        del api.args["acceptance_artifact_digest"]
    elif fault == "digest":
        api.args["acceptance_artifact_digest"] = "sha256:" + "0" * 64
    elif fault == "swapped":
        api.acceptance["id"] = 81
    elif fault == "expired":
        api.acceptance["expired"] = True
    elif fault == "tampered":
        api.archives[80] += b"extra"
    elif fault == "wrong-run":
        api.acceptance["workflow_run"]["id"] = 71
    elif fault == "fork":
        api.signer["head_repository"]["full_name"] = "other/repository"
    elif fault == "branch":
        api.signer["head_branch"] = "other"
    elif fault == "actor":
        api.permission["role_name"] = "write"
    elif fault == "attempt":
        api.signer["run_attempt"] = 2
    elif fault == "job":
        api.job["conclusion"] = "skipped"
    elif fault == "workflow":
        api.signer["conclusion"] = "failure"
    elif fault == "unsigned":
        api.signed = False
    elif fault == "certificate":
        api.signing_uri += "0"
    session = ReleaseSession(api, api.directory, tmp_path / "progress.json", **api.args)
    if fault == "drift":
        (api.directory / "DocWen-windows-x64.zip").write_bytes(b"tampered")
    with pytest.raises(PublicationError):
        session.publish(notes="test")
    with pytest.raises(PublicationError):
        session.write_once("create-tag", "POST", "unused")
    with pytest.raises(PublicationError):
        session.ensure_tag()
    assert not api.writes


def test_legacy_session_cannot_write(tmp_path):
    from tests.support.publication import DIGEST, FakeGitHub

    output, _ = candidate(tmp_path)
    api = FakeGitHub()
    session = ReleaseSession(
        api,
        output,
        tmp_path / "progress.json",
        repository=REPOSITORY,
        version=VERSION,
        commit=COMMIT,
        artifact_id=20,
        artifact_digest=DIGEST,
        acceptance_artifact_id=80,
        acceptance_artifact_digest="sha256:" + "1" * 64,
    )
    with pytest.raises(PublicationError, match="read-only"):
        session.publish(notes="test")
    assert not api.writes


def test_resume_rejects_another_attested_declaration(admission, tmp_path):
    api = admission
    receipt = tmp_path / "progress.json"
    session = ReleaseSession(api, api.directory, receipt, **api.args)
    session.publish(notes="test")
    writes = api.writes[:]
    api.declaration["results"]["client"]["scenarios"]["protocol-2.1"]["receiptSha256"] = "e" * 64
    api.bind_declaration()
    with pytest.raises(PublicationError, match="receipt identity"):
        ReleaseSession(api, api.directory, receipt, restored_progress=receipt.read_bytes(), **api.args)
    assert api.writes == writes


@pytest.mark.parametrize(
    "fault",
    [
        "candidate-id",
        "candidate-digest",
        "acceptance-id",
        "acceptance-digest",
        "resume-id",
        "resume-digest",
        "expired",
        "valid",
        "receipt-only",
        "prepared-expired",
        "prepared-unlinked",
        "prepared-valid",
    ],
)
def test_publish_cli_requires_complete_trusted_inputs_before_remote_writes(admission, tmp_path, fault, capsys):
    api = admission
    options = {
        "--artifact-id": "20",
        "--claim-id": "91",
        "--run-id": "90",
        "--attempt": "1",
        "--artifact-digest": api.artifact["digest"],
        "--acceptance-artifact-id": "80",
        "--acceptance-artifact-digest": api.acceptance["digest"],
    }
    if fault == "candidate-id":
        options["--artifact-id"] = "0"
    if fault == "candidate-digest":
        del options["--artifact-digest"]
    if fault == "acceptance-id":
        del options["--acceptance-artifact-id"]
    if fault == "acceptance-digest":
        del options["--acceptance-artifact-digest"]
    if fault == "resume-id":
        options["--resume-artifact-digest"] = "e" * 64
    if fault == "resume-digest":
        options["--resume-artifact-id"] = "33"
    receipt = tmp_path / "progress.json"
    if fault.startswith("prepared-"):
        prepared = tmp_path / "prepared.json"
        ReleaseSession(api, api.directory, prepared, **api.args).prepare_publication()
        checkpoint = prepared.read_bytes()
        if fault == "prepared-unlinked":
            receipt.write_bytes(checkpoint)
        else:
            receipt.hardlink_to(prepared)
        options["--prepared"] = str(prepared)
        api.signed_subjects.clear()
    if fault in ("expired", "prepared-expired"):
        api.acceptance["expired"] = True
    if fault == "receipt-only":
        receipt.write_bytes(canonical_json({"stage": "candidate-verified", "provenance": "verified"}))
    notes = tmp_path / "CHANGELOG.md"
    notes.write_text(f"## {VERSION}\nrelease", encoding="utf-8")
    args = [
        "publish",
        "--repository",
        REPOSITORY,
        "--version",
        VERSION,
        "--commit",
        COMMIT,
        "--directory",
        str(api.directory),
        "--receipt",
        str(receipt),
        "--notes",
        str(notes),
    ]
    result = publication.main(args + [item for pair in options.items() for item in pair])
    if fault.startswith("prepared-"):
        assert prepared.read_bytes() == checkpoint
        if fault != "prepared-valid":
            assert receipt.read_bytes() == checkpoint
    if fault in ("valid", "prepared-valid"):
        assert result == 0
        assert api.release["draft"] is False and len(api.writes) == 9
        assert api.signed_subjects == ["acceptance.json"]
        return
    assert result == 1
    if fault in ("expired", "prepared-expired"):
        assert "acceptance artifact expired" in capsys.readouterr().err
        assert not api.signed_subjects
    assert not api.writes


@pytest.mark.parametrize("fault", ["none", "tag", "actor", "branch", "workflow-sha", "candidate"])
def test_declaration_workflow_runs_default_branch_code_against_bound_candidate(admission, monkeypatch, tmp_path, fault):
    api = admission
    api.signer.update(status="in_progress", conclusion=None)
    monkeypatch.setattr(workflow, "GitHub", lambda _: api)
    env = {
        "GITHUB_REPOSITORY": REPOSITORY,
        "GITHUB_RUN_ID": "70",
        "GITHUB_RUN_ATTEMPT": "1",
        "GITHUB_EVENT_NAME": "workflow_dispatch",
        "GITHUB_REF": "refs/heads/main",
        "GITHUB_SHA": "c" * 40,
        "GITHUB_WORKFLOW_SHA": "c" * 40,
        "GITHUB_WORKFLOW_REF": f"{REPOSITORY}/{gate.WORKFLOW}@refs/heads/main",
        "GITHUB_ACTOR": "maintainer",
        "GITHUB_TRIGGERING_ACTOR": "maintainer",
        "GITHUB_OUTPUT": str(tmp_path / "output"),
        "RUNNER_TEMP": str(tmp_path),
        "DECLARATION": json.dumps(api.declaration),
    }
    if fault == "actor":
        env["GITHUB_TRIGGERING_ACTOR"] = "other"
    if fault == "tag":
        env["GITHUB_REF"] = "refs/tags/main"
    if fault == "branch":
        env["GITHUB_REF"] = "refs/heads/other"
    if fault == "workflow-sha":
        env["GITHUB_WORKFLOW_SHA"] = "a" * 40
    if fault == "candidate":
        env["DECLARATION"] = json.dumps({**api.declaration, "clientVersion": "9.9.9"})
    for name, value in env.items():
        monkeypatch.setenv(name, value)
    output = tmp_path / gate.RECORD
    if fault == "none":
        monkeypatch.setattr(sys, "argv", ["workflow"])
        workflow.main()
        assert (tmp_path / "output").read_text().strip() == f"commit={COMMIT}"
    monkeypatch.setattr(sys, "argv", ["workflow", "--source", str(api.source)])
    if fault == "none":
        workflow.main()
        assert output.read_bytes() == api.raw
        assert len(api.provenance) == 8
    else:
        with pytest.raises(PublicationError):
            workflow.main()
        assert not output.exists()
    assert not api.writes


def test_acceptance_workflow_is_separate_from_candidate_and_publish():
    job_spec = yaml.load((contract.SOURCE_ROOT / gate.WORKFLOW).read_text(encoding="utf-8"), Loader=yaml.BaseLoader)
    assert set(job_spec["on"]) == {"workflow_dispatch"}
    assert set(job_spec["on"]["workflow_dispatch"]["inputs"]) == {"declaration"}
    job = job_spec["jobs"]["acceptance"]
    assert job["name"] == gate.JOB and job["environment"] == "release"
    assert job["if"] == "github.ref == format('refs/heads/{0}', github.event.repository.default_branch)"
    assert job["permissions"] == {"contents": "read", "actions": "read", "attestations": "write", "id-token": "write"}
    steps = job["steps"]
    assert [s["uses"].split("@")[0] for s in steps if "uses" in s] == [
        "actions/checkout",
        "actions/checkout",
        "actions/attest-build-provenance",
        "actions/upload-artifact",
    ]
    assert all(len(s["uses"].split("@")[1]) == 40 for s in steps if "uses" in s)
    assert all(
        s["with"]["persist-credentials"] == "false" for s in steps if s.get("uses", "").startswith("actions/checkout@")
    )
    assert steps[4]["with"]["subject-path"] == steps[5]["with"]["path"] == "${{ runner.temp }}/acceptance.json"
    assert steps[5]["with"]["overwrite"] == "false"
    assert all("inputs.declaration" not in s.get("run", "") for s in steps)


def test_historical_push_recovers_and_reads_published_bytes_only(tmp_path, monkeypatch):
    from tests.support.publication import FakeGitHub

    directory, manifest = candidate(tmp_path)
    api = FakeGitHub()
    api.run["event"] = "push"
    archive = zip_bytes({p.name: p.read_bytes() for p in directory.iterdir()})
    api.artifact["digest"] = digest(archive)
    public = contract.publication_assets(directory, manifest)
    assets = []
    for index, (name, record) in enumerate(public.items(), 100):
        assets.append(
            {
                "id": index,
                "name": name,
                "size": record["bytes"],
                "digest": "sha256:" + record["sha256"],
                "state": "uploaded",
            }
        )
        api.bytes[index] = (directory / name).read_bytes()
    api.release = {
        "id": 41,
        "tag_name": VERSION,
        "prerelease": False,
        "draft": False,
        "immutable": True,
        "published_at": "2026-10-01T12:00:00Z",
        "assets": assets,
    }

    def run(args, **kwargs):
        if args[:2] == ["gh", "api"]:
            kwargs["stdout"].write(archive)
        else:
            assert args[:3] == ["gh", "attestation", "verify"]
            assert args[args.index("--source-ref") + 1] == f"refs/tags/{VERSION}"
        return subprocess.CompletedProcess(args, 0, stdout="", stderr="")

    monkeypatch.setattr(publication, "GitHub", lambda _: api)
    monkeypatch.setattr(publication.subprocess, "run", run)
    fetched = tmp_path / "fetched"
    common = [
        "--repository",
        REPOSITORY,
        "--version",
        VERSION,
        "--commit",
        COMMIT,
        "--artifact-id",
        "20",
        "--directory",
        str(fetched),
    ]
    assert publication.main(["fetch", *common]) == 0
    assert publication.main(["verify", *common, "--receipt", str(tmp_path / "readback.json")]) == 0
    assert len(api.downloads) == 6 and not api.writes
    assert (
        publication.main(
            [
                "publish",
                *common,
                "--artifact-digest",
                api.artifact["digest"],
                "--acceptance-artifact-id",
                "80",
                "--acceptance-artifact-digest",
                "f" * 64,
                "--receipt",
                str(tmp_path / "progress.json"),
                "--notes",
                "CHANGELOG.md",
            ]
        )
        == 1
    )
    assert not api.writes


def test_denied_rerun_actor_cannot_use_original_maintainer(admission, tmp_path):
    api = admission
    api.signer["triggering_actor"] = {"login": "reader", "type": "User", "id": 456}
    session = ReleaseSession(api, api.directory, tmp_path / "progress.json", **api.args)
    with pytest.raises(PublicationError, match="permission required"):
        session.publish(notes="test")
    assert not api.writes


@pytest.mark.parametrize("change", ["empty", "duplicate", "path", "platform"])
def test_reject_invalid_candidate_requirements(admission, monkeypatch, change):
    api = admission
    policy = contract.parse_object(gate._read_policy(api.source, COMMIT))
    platforms = policy["platforms"]
    if change == "empty":
        platforms["windows"] = []
    if change == "duplicate":
        platforms["linux"].append("gui")
    if change == "path":
        platforms["client"].append("local/path")
    if change == "platform":
        del platforms["macos"]
    monkeypatch.setattr(gate, "_read_policy", lambda source, commit: canonical_json(policy))
    with pytest.raises(PublicationError):
        gate.requirements(api.source, COMMIT)
