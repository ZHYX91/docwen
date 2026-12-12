"""Validate a maintainer's declaration about privately retained native acceptance evidence."""

from __future__ import annotations

import hashlib
import io
import json
import re
import stat
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any
from urllib.parse import quote

from scripts.release.publication_contract import SCHEMA, canonical_json, parse_object, require
from scripts.release.publication_http import GitHub

WORKFLOW = ".github/workflows/candidate-acceptance.yml"
REQUIREMENTS = "release/acceptance-requirements.v1.json"
RECORD = "acceptance.json"
JOB = "Verify native acceptance declaration"
LIMIT = 65536


def _require_digest(value: Any) -> None:
    require(isinstance(value, str) and bool(re.fullmatch("[0-9a-f]{64}", value)), "invalid evidence SHA-256")


def _read_policy(source: Path, commit: str) -> bytes:
    return subprocess.check_output(
        ["git", "--no-replace-objects", "cat-file", "blob", f"{commit}:{REQUIREMENTS}"], cwd=source, timeout=30
    )


def requirements(source: Path, commit: str) -> tuple[dict[str, list[str]], str]:
    """Read the policy from the frozen commit, never from the declaration."""
    require(bool(re.fullmatch("[0-9a-f]{40}", commit)), "invalid acceptance commit")
    data = _read_policy(source, commit)
    value = parse_object(data)
    require(
        set(value) == {"schema", "platforms"} and value["schema"] == "docwen-acceptance-requirements-v1",
        "invalid acceptance requirements",
    )
    platforms = value["platforms"]
    require(
        isinstance(platforms, dict) and set(platforms) == {"windows", "linux", "macos", "client"},
        "invalid required platforms",
    )
    for scenarios in platforms.values():
        require(
            isinstance(scenarios, list)
            and bool(scenarios)
            and all(isinstance(key, str) and re.fullmatch("[a-z0-9.-]+", key) for key in scenarios)
            and len(set(scenarios)) == len(scenarios),
            "invalid required scenarios",
        )
    return platforms, hashlib.sha256(data).hexdigest()


def verify_declaration(
    declaration: Any,
    manifest: dict[str, Any],
    *,
    artifact_id: int,
    digest: Any,
    manifest_sha256: str,
    source: Path,
) -> None:
    """Require the exact verified v3 manifest and complete per-scenario evidence digests."""
    require(manifest["schema"] == SCHEMA, "native acceptance requires a v3 candidate")
    require(
        type(artifact_id) is int
        and artifact_id > 0
        and isinstance(digest, str)
        and bool(re.fullmatch("sha256:[0-9a-f]{64}", digest)),
        "invalid acceptance candidate identity",
    )
    _require_digest(manifest_sha256)
    platforms, requirements_digest = requirements(source, manifest["sourceCommit"])
    require(isinstance(declaration, dict) and isinstance(declaration.get("results"), dict), "missing native results")
    results = declaration["results"]
    require(set(results) == set(platforms), "native platform coverage mismatch")
    for platform, required in platforms.items():
        result = results[platform]
        require(
            isinstance(result, dict)
            and set(result) == {"nativeCloseout", "scenarios", "status"}
            and result["status"] == "passed"
            and result["nativeCloseout"] == "confirmed",
            "native completion not confirmed",
        )
        scenarios = result["scenarios"]
        require(isinstance(scenarios, dict) and set(scenarios) == set(required), "native scenario coverage mismatch")
        for item in scenarios.values():
            require(
                isinstance(item, dict) and set(item) == {"status", "receiptSha256"} and item["status"] == "passed",
                "native scenario missing or failed",
            )
            _require_digest(item["receiptSha256"])
    expected = {
        "schema": "docwen-native-declaration-v1",
        "repository": manifest["repository"],
        "sourceCommit": manifest["sourceCommit"],
        "sourceTree": manifest["client"]["sourceTree"],
        "version": manifest["version"],
        "clientVersion": manifest["client"]["version"],
        "artifactId": artifact_id,
        "artifactDigest": digest,
        "manifestSha256": manifest_sha256,
        "requirementsSha256": requirements_digest,
        "assets": manifest["assets"],
        "results": results,
    }
    require(canonical_json(declaration) == canonical_json(expected), "native declaration candidate mismatch")


def workflow_origin(api: GitHub, run_id: int, attempt: int, *, completed: bool) -> dict[str, Any]:
    """Check the workflow, original actor and rerun initiator against the repository."""
    prefix = f"/repos/{api.repository}"
    repo = api.get(prefix)
    branch = repo.get("default_branch")
    require(
        repo.get("full_name") == api.repository and isinstance(branch, str) and bool(branch),
        "acceptance default branch missing",
    )
    path = f"{prefix}/actions/runs/{run_id}/attempts/{attempt}"
    run = api.get(path)
    require(
        run.get("id") == run_id
        and run.get("run_attempt") == attempt
        and run.get("event") == "workflow_dispatch"
        and run.get("repository", {}).get("full_name") == api.repository
        and run.get("head_repository", {}).get("full_name") == api.repository
        and run.get("head_branch") == branch
        and run.get("path") == WORKFLOW
        and bool(re.fullmatch("[0-9a-f]{40}", str(run.get("head_sha", "")))),
        "untrusted acceptance workflow",
    )
    if completed:
        require(
            run.get("status") == "completed" and run.get("conclusion") == "success", "acceptance workflow did not pass"
        )
        jobs = api.get(path + "/jobs?per_page=100")
        require(
            jobs.get("total_count") == 1
            and len(jobs.get("jobs", [])) == 1
            and jobs["jobs"][0].get("name") == JOB
            and jobs["jobs"][0].get("conclusion") == "success",
            "acceptance job did not pass",
        )
    else:
        require(run.get("status") == "in_progress", "inactive acceptance workflow")
    actors = {}
    verified: set[tuple[str, int]] = set()
    for key in ("actor", "triggering_actor"):
        user = run.get(key)
        require(
            isinstance(user, dict)
            and user.get("type") == "User"
            and type(user.get("id")) is int
            and user["id"] > 0
            and isinstance(user.get("login"), str)
            and bool(user["login"]),
            "acceptance maintainer missing",
        )
        actor_key = (user["login"], user["id"])
        if actor_key not in verified:
            permission = api.get(f"{prefix}/collaborators/{quote(user['login'], safe='')}/permission")
            require(
                permission.get("role_name") in ("admin", "maintain")
                and permission.get("user", {}).get("id") == user["id"],
                "acceptance maintainer permission required",
            )
            verified.add(actor_key)
        actors[key] = {"login": user["login"], "id": user["id"]}
    return {
        "workflow": WORKFLOW,
        "runId": run_id,
        "runAttempt": attempt,
        "ref": f"refs/heads/{branch}",
        "commit": run["head_sha"],
        **actors,
    }


def verify_attestation(api: GitHub, origin: dict[str, Any], raw: bytes) -> None:
    """Match a verified signing certificate to this exact Actions run and attempt."""
    with tempfile.TemporaryDirectory(prefix="docwen-acceptance-") as temp:
        subject = Path(temp) / RECORD
        subject.write_bytes(raw)
        result = subprocess.run(
            [
                "gh",
                "attestation",
                "verify",
                str(subject),
                "--repo",
                api.repository,
                "--source-ref",
                origin["ref"],
                "--source-digest",
                origin["commit"],
                "--signer-workflow",
                f"{api.repository}/{WORKFLOW}",
                "--deny-self-hosted-runners",
                "--format",
                "json",
            ],
            capture_output=True,
            timeout=120,
        )
        require(result.returncode == 0 and subject.read_bytes() == raw, "acceptance provenance verification failed")
    uri = f"https://github.com/{api.repository}/actions/runs/{origin['runId']}/attempts/{origin['runAttempt']}"
    results = json.loads(result.stdout)
    require(
        isinstance(results, list)
        and any(
            item["verificationResult"]["signature"]["certificate"].get("runInvocationURI") == uri for item in results
        ),
        "acceptance provenance run mismatch",
    )


def verify_acceptance(
    api: GitHub,
    manifest: dict[str, Any],
    identity: dict[str, Any],
    *,
    source: Path,
) -> str:
    """Read only the explicitly selected, completed, independently attested declaration."""
    artifact_id = identity["acceptanceArtifactId"]
    digest = identity["acceptanceArtifactDigest"]
    path = f"/repos/{api.repository}/actions/artifacts/{artifact_id}"
    artifact = api.get(path)
    require(artifact.get("expired") is False, "acceptance artifact expired or expiration status missing")
    match = re.fullmatch(r"docwen-acceptance-([1-9][0-9]*)-([1-9][0-9]*)", artifact.get("name", ""))
    require(
        match is not None
        and artifact.get("id") == artifact_id
        and artifact.get("digest") == digest
        and type(artifact.get("size_in_bytes")) is int
        and 0 < artifact["size_in_bytes"] <= 2 * LIMIT,
        "acceptance artifact identity mismatch",
    )
    assert match is not None
    run_id, attempt = map(int, match.groups())
    origin = workflow_origin(api, run_id, attempt, completed=True)
    run = artifact.get("workflow_run", {})
    require(run.get("id") == run_id and run.get("head_sha") == origin["commit"], "acceptance artifact run mismatch")
    response = subprocess.run(["gh", "api", path + "/zip"], capture_output=True, timeout=60)
    require(
        response.returncode == 0
        and len(response.stdout) == artifact["size_in_bytes"]
        and "sha256:" + hashlib.sha256(response.stdout).hexdigest() == digest,
        "acceptance download digest mismatch",
    )
    with zipfile.ZipFile(io.BytesIO(response.stdout)) as bundle:
        require(bundle.namelist() == [RECORD], "unexpected acceptance ZIP inventory")
        member = bundle.getinfo(RECORD)
        require(
            member.orig_filename == RECORD
            and stat.S_IFMT(member.external_attr >> 16) in (0, stat.S_IFREG)
            and 0 < member.file_size <= LIMIT
            and not member.flag_bits & 1,
            "invalid acceptance ZIP member",
        )
        raw = bundle.read(member)
    record = parse_object(raw)
    require(
        set(record) == {"schema", "origin", "declaration"}
        and record["schema"] == "docwen-candidate-acceptance-v1"
        and canonical_json(record["origin"]) == canonical_json(origin)
        and canonical_json(record) == raw,
        "untrusted acceptance record",
    )
    verify_attestation(api, origin, raw)
    verify_declaration(
        record["declaration"],
        manifest,
        artifact_id=identity["artifactId"],
        digest=identity["artifactDigest"],
        manifest_sha256=identity["manifestSha256"],
        source=source,
    )
    return hashlib.sha256(raw).hexdigest()
