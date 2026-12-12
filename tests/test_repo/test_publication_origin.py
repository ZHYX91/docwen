from __future__ import annotations

import json
from pathlib import Path

import pytest
from scripts.release import publication
from scripts.release.publication_contract import PublicationError, verify_origin
from scripts.release.publication_session import ReleaseSession, verify_candidate_jobs
from tests.support.publication import COMMIT, DIGEST, REPOSITORY, VERSION, FakeGitHub, candidate
from tests.test_repo.test_publication_acceptance import admitted
from tests.test_repo.test_publication_client import prepared  # noqa: F401

pytestmark = pytest.mark.unit


@pytest.mark.parametrize(
    "status,conclusion", [("in_progress", None), ("completed", "success"), ("completed", "failure")]
)
@pytest.mark.parametrize("event", ["push", "workflow_dispatch"])
def test_candidate_origin_accepts_its_active_run_and_recovery_after_publisher_failure(
    tmp_path: Path, status: str, conclusion: str | None, event: str
) -> None:
    _, manifest = candidate(tmp_path)
    api = FakeGitHub()
    api.run.update(status=status, conclusion=conclusion, event=event)
    verify_origin(manifest, api.run, api.artifact, digest=DIGEST)
    verify_candidate_jobs(api.jobs)


@pytest.mark.parametrize(
    "field,value",
    [
        ("run_attempt", 2),
        ("head_sha", "f" * 40),
        ("head_branch", "main"),
        ("event", "pull_request"),
        ("status", "queued"),
    ],
)
def test_candidate_origin_rejects_another_attempt_source_ref_or_trigger(tmp_path: Path, field: str, value) -> None:
    _, manifest = candidate(tmp_path)
    api = FakeGitHub()
    api.run[field] = value
    with pytest.raises(PublicationError):
        verify_origin(manifest, api.run, api.artifact, digest=DIGEST)


@pytest.mark.parametrize("failure", ["failure", "skipped", "cancelled", "missing", "duplicate"])
@pytest.mark.parametrize("name", ["verify-release", "Tests on macos-15"])
def test_candidate_requires_every_producer_job_even_when_the_parent_run_is_complete(failure: str, name: str) -> None:
    api = FakeGitHub()
    job = next(job for job in api.jobs["jobs"] if job["name"] == name)
    if failure == "missing":
        api.jobs["jobs"].remove(job)
    elif failure == "duplicate":
        api.jobs["jobs"].append(job.copy())
    else:
        job["conclusion"] = failure
    api.jobs["total_count"] = len(api.jobs["jobs"])
    with pytest.raises(PublicationError, match="required candidate job did not pass"):
        verify_candidate_jobs(api.jobs)


def test_candidate_requires_the_current_macos_runner_job() -> None:
    api = FakeGitHub()
    job = next(job for job in api.jobs["jobs"] if job["name"] == "Tests on macos-15")
    job["name"] = "Tests on macos-14"
    with pytest.raises(PublicationError, match="required candidate job did not pass: Tests on macos-15"):
        verify_candidate_jobs(api.jobs)


@pytest.mark.parametrize("branch_candidate", [False, True])
def test_fetch_publish_and_independent_readback_reuse_one_exact_candidate(
    tmp_path: Path, monkeypatch, branch_candidate: bool, request
) -> None:
    """Exercise all CLI stages with a real ZIP and in-memory remote writes."""

    source_ref = "refs/heads/release/candidate" if branch_candidate else f"refs/tags/{VERSION}"
    api = admitted(request.getfixturevalue("prepared"), monkeypatch, source_ref=source_ref)
    directory = api.directory
    api.run.update(status="in_progress", conclusion=None)
    if branch_candidate:
        api.tag = None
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
        "--artifact-digest",
        api.artifact["digest"],
    ]
    assert publication.main(["fetch", *common]) == 0
    assert {p.name: p.read_bytes() for p in fetched.iterdir()} == {p.name: p.read_bytes() for p in directory.iterdir()}
    inspection = tmp_path / "inspection.json"
    assert publication.main(["inspect", *common, "--receipt", str(inspection)]) == 0
    inspected = json.loads(inspection.read_text(encoding="utf-8"))
    assert inspected["stage"] == "candidate-verified"
    assert inspected["origin"]["sourceRef"] == source_ref
    assert inspected["provenance"] == "verified"
    original = inspection.read_bytes()
    assert publication.main(["inspect", *common, "--receipt", str(inspection)]) == 1
    assert inspection.read_bytes() == original
    assert not api.writes and not api.downloads
    if branch_candidate:
        assert api.tag is None
    notes = tmp_path / "CHANGELOG.md"
    notes.write_text(f"# Changes\n\n## {VERSION}\nReady\n", encoding="utf-8")
    receipt = tmp_path / "progress.json"
    assert (
        publication.main(
            [
                "publish",
                "--claim-id",
                "91",
                "--run-id",
                "90",
                "--attempt",
                "1",
                *common,
                "--acceptance-artifact-id",
                "80",
                "--acceptance-artifact-digest",
                api.acceptance["digest"],
                "--receipt",
                str(receipt),
                "--notes",
                str(notes),
            ]
        )
        == 0
    )
    assert len(api.writes) == (10 if branch_candidate else 9)
    assert not api.downloads
    writes = api.writes[:]
    readback = tmp_path / "readback.json"
    acceptance = (
        ["--acceptance-artifact-id", "80", "--acceptance-artifact-digest", api.acceptance["digest"]]
        if branch_candidate
        else []
    )
    state = json.loads(receipt.read_bytes())
    if branch_candidate:
        binding = f"{state['releaseId']}:{state['draftCreationId']}:{state['creationBasis']}"
        acceptance += ["--publication-binding", binding]
    assert publication.main(["verify", *common, *acceptance, "--notes", str(notes), "--receipt", str(readback)]) == 0
    result = json.loads(readback.read_bytes())
    assert result["creationBasis"] == ("created" if branch_candidate else "observed")
    assert result["draftCreationId"] == state["draftCreationId"]
    original = readback.read_bytes()
    if branch_candidate:
        state = json.loads(original)
        assert state["acceptanceArtifactId"] == 80
        assert state["acceptanceArtifactDigest"] == api.acceptance["digest"]
    for operation in ("inspect", "verify"):
        assert publication.main([operation, *common, "--receipt", str(readback)]) == 1
        assert readback.read_bytes() == original
    assert api.writes == writes
    assert len(api.downloads) == 7
    assert len(api.provenance) == 32
    assert api.signed_subjects == ["acceptance.json"]
    run_reads = [path for path in api.reads if "/actions/runs/" in path and "/jobs?" not in path]
    assert run_reads and set(run_reads) == {f"/repos/{REPOSITORY}/actions/runs/10/attempts/1"}


@pytest.mark.parametrize("field,value", [("id", 21), ("expired", True), ("digest", None), ("digest", "short")])
def test_explicit_artifact_lookup_rejects_missing_or_unusable_identity(field, value) -> None:
    api = FakeGitHub()
    api.artifact[field] = value
    with pytest.raises(PublicationError):
        publication.artifact_digest(api, 20)
    assert api.writes == []


def test_candidate_source_verification_reads_original_attempt_after_workflow_rerun(tmp_path: Path) -> None:
    directory, _ = candidate(tmp_path)
    api = FakeGitHub()
    session = ReleaseSession(
        api,
        directory,
        tmp_path / "progress.json",
        repository=REPOSITORY,
        version=VERSION,
        commit=COMMIT,
        artifact_id=20,
        artifact_digest=DIGEST,
    )
    session.verify_source()
    assert f"/repos/{REPOSITORY}/actions/runs/10/attempts/1" in api.reads
    assert f"/repos/{REPOSITORY}/actions/runs/10" not in api.reads
