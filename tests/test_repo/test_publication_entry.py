from __future__ import annotations

import subprocess
from pathlib import Path

import pytest
import yaml
from scripts.release import publication_client
from scripts.release.publication_contract import PublicationError
from scripts.release.publication_entry import main, route
from tests.test_repo.test_publication_client import prepared  # noqa: F401

pytestmark = pytest.mark.unit


@pytest.mark.parametrize(
    "operation,artifact,resume,event",
    [
        ("publish", "", "", "workflow_dispatch"),
        ("verify", "20", "", "workflow_dispatch"),
        ("verify", "", "", "push"),
    ],
)
def test_macos_only_cannot_publish_or_recover_a_full_candidate(operation, artifact, resume, event):
    with pytest.raises(PublicationError, match="package verification only"):
        route(
            version="0.12.0",
            source_ref="refs/heads/mac",
            event=event,
            operation=operation,
            artifact_id=artifact,
            resume_id=resume,
            macos_only=True,
        )


def test_macos_only_has_no_publication_or_hosted_readback_route():
    result = route(
        version="0.12.0",
        source_ref="refs/heads/mac",
        event="workflow_dispatch",
        operation="verify",
        artifact_id="",
        resume_id="",
        macos_only=True,
    )
    assert result["build"] == "true" and result["publish"] == result["verify_hosted"] == "false"


@pytest.mark.parametrize(
    "event,operation,ref,artifact,resume,build,publish,verify_hosted",
    [
        ("workflow_dispatch", "verify", "refs/heads/feature/pr", "", "", True, False, False),
        ("workflow_dispatch", "publish", "refs/heads/feature/pr", "20", "", False, True, False),
        ("workflow_dispatch", "publish", "refs/tags/0.12.0", "20", "80", False, True, False),
        ("workflow_dispatch", "verify", "refs/tags/0.12.0", "20", "", False, False, True),
    ],
)
def test_routes_keep_manual_candidate_acceptance_separate_from_publication(
    event, operation, ref, artifact, resume, build, publish, verify_hosted
) -> None:
    result = route(
        version="0.12.0",
        source_ref=ref,
        event=event,
        operation=operation,
        artifact_id=artifact,
        resume_id=resume,
        artifact_digest="a" * 64 if artifact else "",
        acceptance_id="55" if publish else "",
        acceptance_digest="sha256:" + "b" * 64 if publish else "",
        resume_digest="c" * 64 if resume else "",
    )
    assert result == {
        "version": "0.12.0",
        "source_ref": ref,
        "build": str(build).lower(),
        "publish": str(publish).lower(),
        "verify_hosted": str(verify_hosted).lower(),
    }


@pytest.mark.parametrize(
    "updates",
    [
        {"source_ref": "refs/tags/v0.12.0"},
        {"source_ref": "refs/tags/0.11.0"},
        {"source_ref": "refs/heads/"},
        {"event": "pull_request"},
        {"event": "push", "source_ref": "refs/tags/0.12.0"},
        {"operation": "publish"},
        {"operation": "publish", "source_ref": "refs/tags/0.12.0"},
        {"event": "push", "source_ref": "refs/heads/main"},
        {"operation": "preflight"},
        {"artifact_id": "0"},
        {"artifact_id": "latest"},
        {"resume_id": "80"},
        {"resume_id": "80", "artifact_id": "20"},
        {"version": "0.12.0-rc1"},
    ],
)
def test_routes_reject_ambiguous_or_unrelated_inputs(updates) -> None:
    values = {
        "version": "0.12.0",
        "source_ref": "refs/heads/main",
        "event": "workflow_dispatch",
        "operation": "verify",
        "artifact_id": "",
        "resume_id": "",
    }
    with pytest.raises(PublicationError):
        route(**(values | updates))


@pytest.mark.parametrize(
    "updates",
    [
        {"artifact_digest": ""},
        {"artifact_id": ""},
        {"artifact_id": "1²"},
        {"artifact_digest": "g" * 64},
        {"acceptance_id": ""},
        {"acceptance_digest": ""},
        {"acceptance_id": "20"},
        {"acceptance_digest": "sha256:" + "a" * 64},
        {"resume_id": ""},
        {"resume_digest": ""},
        {"resume_id": "55"},
        {"resume_digest": "b" * 64},
        {"operation": "verify"},
        {"macos_only": True},
    ],
)
def test_publish_requires_three_distinct_paired_identities_when_resuming(updates):
    valid = {
        "operation": "publish",
        "event": "workflow_dispatch",
        "version": "0.12.0",
        "source_ref": "refs/heads/main",
        "artifact_id": "20",
        "artifact_digest": "a" * 64,
        "acceptance_id": "55",
        "acceptance_digest": "b" * 64,
        "resume_id": "80",
        "resume_digest": "c" * 64,
    }
    with pytest.raises(PublicationError):
        route(**(valid | updates))


@pytest.mark.parametrize("mismatch", [None, "commit", "ref", "core-version", "client", "lock", "schema"])
def test_entry_binds_actual_git_checkout_before_writing_job_outputs(
    tmp_path: Path, mismatch: str | None, request, monkeypatch
) -> None:
    real_git = publication_client._git
    source, *_ = request.getfixturevalue("prepared")
    monkeypatch.setattr(publication_client, "_git", real_git)
    subprocess.run(["git", "init", "-b", "candidate"], cwd=source, check=True, capture_output=True)
    (source / "pyproject.toml").write_bytes(b'[project]\nversion = "0.12.0"\n')
    (source / ".gitattributes").write_text("* text=auto eol=lf\n", encoding="utf-8")
    subprocess.run(["git", "add", "."], cwd=source, check=True, capture_output=True)
    subprocess.run(
        [
            "git",
            "-c",
            "user.name=Fixture",
            "-c",
            "user.email=fixture@example.invalid",
            "-c",
            "commit.gpgsign=false",
            "commit",
            "-m",
            "fixture",
        ],
        cwd=source,
        check=True,
        capture_output=True,
    )
    commit = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=source, text=True).strip()
    if mismatch == "core-version":
        (source / "pyproject.toml").write_bytes(b'[project]\nversion = "0.13.0"\n')
    if mismatch in ("client", "lock", "schema"):
        relative = {
            "client": publication_client.CLIENT_INPUTS[0],
            "lock": publication_client.CLIENT_INPUTS[1],
            "schema": "contracts/schemas/one.json",
        }[mismatch]
        path = source / relative
        path.write_bytes(path.read_bytes() + b" ")
    output = tmp_path / "outputs"
    output.write_text("previous=value\n", encoding="utf-8")
    result = main(
        [
            "--source",
            str(source),
            "--source-ref",
            "refs/heads/missing" if mismatch == "ref" else "refs/heads/candidate",
            "--commit",
            "f" * 40 if mismatch == "commit" else commit,
            "--event",
            "workflow_dispatch",
            "--operation",
            "verify",
            "--github-output",
            str(output),
        ]
    )
    if mismatch:
        assert result == 1
        assert output.read_text(encoding="utf-8") == "previous=value\n"
    else:
        assert result == 0
        assert output.read_text(encoding="utf-8") == (
            "previous=value\nversion=0.12.0\nsource_ref=refs/heads/candidate\n"
            "build=true\npublish=false\nverify_hosted=false\n"
            "client_version=0.1.0\nclient_asset=zhyx91-docwen-machine-client-0.1.0.tgz\n"
        )


def test_msix_preserves_portable_source_and_pairs_exact_identity():
    workflow = yaml.load(Path(".github/workflows/msix.yml").read_text("utf-8"), Loader=yaml.BaseLoader)
    inputs = workflow["on"]["workflow_dispatch"]["inputs"]
    assert inputs["artifact_id"]["required"] == inputs["artifact_digest"]["required"] == "true"
    job = workflow["jobs"]["msix"]
    assert job["env"]["ARTIFACT_DIGEST"] == "${{ inputs.artifact_digest }}"
    commands = [s["run"] for s in job["steps"] if "run" in s]
    assert len(commands) == 4
    assert all(
        '--artifact-id "$env:ARTIFACT_ID" --artifact-digest "$env:ARTIFACT_DIGEST"' in step for step in commands[:2]
    )
    assert '--source "$env:PORTABLE_SOURCE"' in commands[1]
    assert commands[2] == "uv sync --locked"
    assert '--packaging-commit "$env:GITHUB_SHA"' in commands[3]
    checkout = next(s for s in job["steps"] if s.get("with", {}).get("path") == "portable-source")
    assert checkout["if"] == "steps.identity.outputs.portable_commit != github.sha"
    assert checkout["with"]["persist-credentials"] == "false"
    assert checkout["with"]["ref"] == "${{ steps.identity.outputs.portable_commit }}"
