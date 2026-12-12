"""Exact source and artifact inventory used from candidate through publication."""

from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import shutil
import stat
import subprocess
from pathlib import Path
from typing import Any

LEGACY_SCHEMA = "docwen-publication-candidate-v2"
SCHEMA = "docwen-publication-candidate-v3"
SOURCE_ROOT = Path(__file__).resolve().parents[2]
MANIFEST_NAME = "candidate.json"
CHECKSUM_NAME = "SHA256SUMS.txt"
WORKFLOW = ".github/workflows/release.yml"


class PublicationError(RuntimeError):
    """A failed source, package, or publication boundary."""


def command_diagnostic(subject: str, exit_code: int | str, stderr: str | bytes | None) -> str:
    """Keep a bounded failure reason without credentials or transport URLs."""
    message = stderr.decode("utf-8", errors="replace") if isinstance(stderr, bytes) else (stderr or "")
    # Redact before truncating: a secret may cross the final length boundary.
    for key in (
        "GH_TOKEN",
        "GITHUB_TOKEN",
        "GH_ENTERPRISE_TOKEN",
        "GITHUB_ENTERPRISE_TOKEN",
        "HTTPS_PROXY",
        "HTTP_PROXY",
        "ALL_PROXY",
    ):
        if secret := os.environ.get(key):
            message = message.replace(secret, "[redacted]")
    message = re.sub(r"(?i)\b[a-z][a-z0-9+.-]*://[^\s<>\"']+", "[redacted-url]", message)
    message = re.sub(r"(?i)\b(?:bearer|basic)\s+\S+", "[redacted-authorization]", message)
    message = re.sub(r"\b(?:gh[pousr]_[A-Za-z0-9_]+|github_pat_[A-Za-z0-9_]+)", "[redacted-token]", message)
    message = re.sub(
        r"""(?i)(["']?)\b((?:access[_-]?)?token|authorization|password|client[_-]?secret|signature|sig)\1\s*[:=]\s*(?:"[^"]*"|'[^']*'|[^\s,;]+)""",
        r"\2=[redacted]",
        message,
    )
    # Escape control characters through JSON, including terminal escapes/newlines.
    message = "".join(character if character.isprintable() else " " for character in message)
    if len(message) > 1024:
        message = message[:1024] + " [truncated]"
    return f"{subject}; exit_code={exit_code}; stderr={json.dumps(message, ensure_ascii=True)}"


def require(condition: bool, message: str) -> None:
    if not condition:
        raise PublicationError(message)


def file_identity(path: Path) -> dict[str, Any]:
    before = path.lstat()
    require(stat.S_ISREG(before.st_mode) and not path.is_symlink(), f"regular file required: {path.name}")
    require(not getattr(before, "st_file_attributes", 0) & 0x400, f"reparse file rejected: {path.name}")
    with path.open("rb") as stream:
        digest = hashlib.file_digest(stream, "sha256").hexdigest()
    after = path.lstat()
    require(
        (before.st_dev, before.st_ino, before.st_size, before.st_mtime_ns)
        == (after.st_dev, after.st_ino, after.st_size, after.st_mtime_ns),
        f"file changed while hashing: {path.name}",
    )
    return {"bytes": after.st_size, "sha256": digest}


def checked_lock_sha256(repo: Path, *, commit: str = "HEAD") -> str:
    """Bind the lock used for the build to the selected Git source."""

    try:
        committed = subprocess.check_output(["git", "cat-file", "blob", f"{commit}:uv.lock"], cwd=repo, timeout=30)
        actual = file_identity(repo / "uv.lock")["sha256"]
    except (OSError, subprocess.SubprocessError) as exc:
        raise PublicationError("source_contract_unreadable:uv.lock") from exc
    require(actual == hashlib.sha256(committed).hexdigest(), "source_contract_hash_mismatch:uv.lock")
    return str(actual)


def package_names(version: str) -> tuple[str, ...]:
    require(bool(re.fullmatch(r"(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)", version)), "invalid release version")
    return (
        "DocWen-windows-x64.zip",
        f"DocWen-{version}-linux-x64.tar.gz",
        f"DocWenCLI-{version}-linux-x64.tar.gz",
        f"DocWen-{version}-macos-arm64.tar.gz",
        f"DocWenCLI-{version}-macos-arm64.tar.gz",
    )


def package_platform(name: str, version: str) -> str:
    """Resolve an exact declared asset, never its archive extension."""
    names = package_names(version)
    require(name in names, "unknown package asset")
    return dict(zip(names, ("windows", "linux", "linux", "macos", "macos"), strict=True))[name]


def release_asset_names(version: str, client_version: str) -> tuple[str, ...]:
    from scripts.release.publication_client import client_asset_name

    return (*package_names(version), client_asset_name(client_version))


def canonical_json(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def canonical_digest(value: str) -> str:
    digest = value.removeprefix("sha256:")
    require(bool(re.fullmatch(r"[0-9a-f]{64}", digest)), "invalid artifact SHA-256 digest")
    return f"sha256:{digest}"


def read_object(path: Path) -> dict[str, Any]:
    return parse_object(path.read_bytes())


def parse_object(raw: bytes) -> dict[str, Any]:
    def unique(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
        result = dict(pairs)
        require(len(result) == len(pairs), "duplicate JSON key")
        return result

    def reject(value: str) -> None:
        raise PublicationError(f"invalid JSON constant: {value}")

    value = json.loads(raw.decode("utf-8"), object_pairs_hook=unique, parse_constant=reject)
    require(isinstance(value, dict), "JSON object required")
    return value


def checksum_bytes(assets: dict[str, dict[str, Any]]) -> bytes:
    return "".join(f"{assets[name]['sha256']}  {name}\n" for name in sorted(assets)).encode("ascii")


def assemble(
    builds: Path,
    output: Path,
    *,
    repo: str,
    version: str,
    commit: str,
    run_id: int,
    attempt: int,
    source: Path,
    source_ref: str,
    windows_manifest: Path | None = None,
    client_producer: dict[str, Any] | None = None,
    producer_asset: dict[str, object] | None = None,
) -> dict[str, Any]:
    from scripts.release.publication_client import (
        CLIENT_INPUTS,
        NATIVE_INPUTS,
        read_client_source,
        verify_client_archive,
    )

    require(bool(re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repo)), "invalid repository")
    require(bool(re.fullmatch(r"[0-9a-f]{40}", commit)), "invalid source commit")
    require(run_id > 0 and attempt > 0, "invalid candidate run identity")
    require(not output.exists(), "publication output must be new")
    records: dict[str, dict[str, Any]] = {}
    sources: dict[str, Path] = {}
    for name in package_names(version):
        platform = package_platform(name, version)
        package = builds / platform / name
        records[name] = file_identity(package)
        sources[name] = package
    if windows_manifest is not None:
        from scripts.release.windows_candidate import validate

        windows = read_object(windows_manifest)
        validate(windows, repository=repo, version=version, commit=commit)
        require(
            windows["assets"]["DocWen-windows-x64.zip"] == records["DocWen-windows-x64.zip"],
            "final Windows bytes differ from independent producer",
        )
        require(
            windows["origin"]["runId"] == run_id
            and windows["origin"]["runAttempt"] <= attempt
            and windows["origin"]["sourceRef"] == source_ref,
            "final Windows producer origin mismatch",
        )
    manifest: dict[str, Any] = {
        "schema": LEGACY_SCHEMA if client_producer is None else SCHEMA,
        "repository": repo,
        "version": version,
        "sourceCommit": commit,
        "sourceInputs": {name: file_identity(source / name) for name in NATIVE_INPUTS},
        "origin": {"workflow": WORKFLOW, "runId": run_id, "runAttempt": attempt, "sourceRef": source_ref},
        "assets": records,
    }
    if client_producer is None:
        require(
            producer_asset is None and not (source / CLIENT_INPUTS[0]).exists() and not (builds / "client").exists(),
            "client producer required",
        )
    else:
        frozen = read_client_source(source, commit)
        name = frozen["client"]["asset"]
        package = builds / "client" / name
        require(
            list(package.parent.iterdir()) == [package] and not package.parent.is_symlink(),
            "unexpected client build files",
        )
        records[name] = file_identity(package)
        require(records[name] == producer_asset, "staged client differs from producer")
        sources[name] = package
        manifest["sourceInputs"] = frozen["sourceInputs"]
        manifest["client"] = {**frozen["client"], **verify_client_archive(package, frozen), "producer": client_producer}
    verify_manifest(manifest, repository=repo, version=version, commit=commit, source=source)
    # Check every input before making the candidate visible. Publication reuses
    # these exact packages; reproducing builds is an optional engineering check.
    output.mkdir(parents=True)
    for name, path in sources.items():
        shutil.copyfile(path, output / name)
    (output / CHECKSUM_NAME).write_bytes(checksum_bytes(records))
    (output / MANIFEST_NAME).write_bytes(canonical_json(manifest))
    verify_inventory(output, repository=repo, version=version, commit=commit, source=source)
    return manifest


def _verify_identity(identity: Any) -> None:
    require(isinstance(identity, dict) and set(identity) == {"bytes", "sha256"}, "invalid candidate asset identity")
    require(type(identity["bytes"]) is int and 0 < identity["bytes"] <= 2 * 1024**3, "invalid asset size")
    require(
        isinstance(identity["sha256"], str) and bool(re.fullmatch(r"[0-9a-f]{64}", identity["sha256"])),
        "invalid asset digest",
    )


def verify_manifest(
    manifest: dict[str, Any], *, repository: str, version: str, commit: str, source: Path = SOURCE_ROOT
) -> dict[str, Any] | None:
    """Validate either exact schema. Return the bound source for full client archive verification."""
    from scripts.release.publication_client import (
        MAX_PACKAGE,
        NATIVE_INPUTS,
        check_producer,
        read_client_source,
        verify_files,
    )

    schema = manifest.get("schema")
    require(schema in (SCHEMA, LEGACY_SCHEMA), "unsupported candidate manifest")
    fields = {"schema", "repository", "version", "sourceCommit", "origin", "sourceInputs", "assets"}
    require(set(manifest) == (fields | {"client"} if schema == SCHEMA else fields), "unexpected candidate fields")
    require(
        (manifest["repository"], manifest["version"], manifest["sourceCommit"]) == (repository, version, commit)
        and bool(re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repository))
        and bool(re.fullmatch("[0-9a-f]{40}", commit)),
        "candidate source identity mismatch",
    )
    origin = manifest["origin"]
    require(
        isinstance(origin, dict) and set(origin) == {"workflow", "runId", "runAttempt", "sourceRef"},
        "invalid candidate origin",
    )
    require(origin.get("workflow") == WORKFLOW, "unexpected builder workflow")
    require(type(origin.get("runId")) is int and origin["runId"] > 0, "candidate run missing")
    require(type(origin.get("runAttempt")) is int and origin["runAttempt"] > 0, "candidate attempt missing")
    source_ref = origin.get("sourceRef")
    require(
        isinstance(source_ref, str)
        and (
            source_ref == f"refs/tags/{version}"
            or (source_ref.startswith("refs/heads/") and len(source_ref) > len("refs/heads/"))
        ),
        "candidate source ref missing or invalid",
    )
    assets, inputs = manifest["assets"], manifest["sourceInputs"]
    require(isinstance(assets, dict) and isinstance(inputs, dict), "invalid candidate inventories")
    for identity in (*assets.values(), *inputs.values()):
        _verify_identity(identity)
    if schema == LEGACY_SCHEMA:
        require(set(assets) == set(package_names(version)), "candidate asset inventory mismatch")
        require(set(inputs) == set(NATIVE_INPUTS), "source input identities missing")
        return None

    frozen = read_client_source(source, commit)
    expected = frozen["client"]
    require(inputs == frozen["sourceInputs"], "source input identities differ from commit")
    require(set(assets) == set(release_asset_names(version, expected["version"])), "candidate asset inventory mismatch")
    require(assets[expected["asset"]]["bytes"] <= MAX_PACKAGE, "client package too large")
    client = manifest["client"]
    require(
        isinstance(client, dict) and set(client) == set(expected) | {"producer", "files", "integrity"},
        "invalid client record",
    )
    require(all(client[key] == value for key, value in expected.items()), "client differs from selected source")
    check_producer(client["producer"], origin)
    verify_files(client["files"], frozen)
    for identity in client["files"].values():
        _verify_identity(identity)
    integrity = client["integrity"]
    require(
        isinstance(integrity, str) and bool(re.fullmatch(r"sha512-[A-Za-z0-9+/]{86}==", integrity)),
        "invalid client integrity",
    )
    require(
        base64.b64encode(base64.b64decode(integrity[7:])).decode("ascii") == integrity[7:],
        "noncanonical client integrity",
    )
    return frozen


def verify_inventory(
    directory: Path, *, repository: str, version: str, commit: str, source: Path = SOURCE_ROOT
) -> dict[str, Any]:
    from scripts.release.publication_client import verify_client_archive

    for metadata in (MANIFEST_NAME, CHECKSUM_NAME):
        require(file_identity(directory / metadata)["bytes"] <= 1024**2, "candidate metadata too large")
    manifest = read_object(directory / MANIFEST_NAME)
    frozen = verify_manifest(manifest, repository=repository, version=version, commit=commit, source=source)
    names = set(manifest["assets"])
    require(
        {path.name for path in directory.iterdir()} == names | {CHECKSUM_NAME, MANIFEST_NAME},
        "unexpected candidate files",
    )
    if frozen is not None:
        client = manifest["client"]
        checked = verify_client_archive(directory / client["asset"], frozen)
        require(all(client[key] == value for key, value in checked.items()), "client archive identity mismatch")
    for name in names:
        require(file_identity(directory / name) == manifest["assets"][name], f"candidate asset hash mismatch: {name}")
    require(
        (directory / CHECKSUM_NAME).read_bytes() == checksum_bytes(manifest["assets"]), "checksum inventory mismatch"
    )
    return manifest


def publication_assets(directory: Path, manifest: dict[str, Any]) -> dict[str, dict[str, Any]]:
    return {**manifest["assets"], CHECKSUM_NAME: file_identity(directory / CHECKSUM_NAME)}


def verify_origin(manifest: dict[str, Any], run: dict[str, Any], artifact: dict[str, Any], *, digest: str) -> None:
    origin = manifest["origin"]
    require(run.get("id") == origin["runId"] and run.get("run_attempt") == origin["runAttempt"], "wrong candidate run")
    # The candidate is consumed later in its own run. A completed run can also
    # have failed only during publication; exact producer jobs are checked separately.
    require(run.get("status") in {"in_progress", "completed"}, "candidate run has not started")
    require(
        run.get("head_sha") == manifest["sourceCommit"] and run.get("path") == WORKFLOW, "candidate source mismatch"
    )
    require(run.get("event") in {"push", "workflow_dispatch"}, "unexpected candidate trigger")
    if manifest.get("schema") == SCHEMA:
        require(run["event"] == "workflow_dispatch", "client candidate requires explicit verification")
    source_ref = origin["sourceRef"]
    require(run.get("head_branch") == source_ref.split("/", 2)[2], "candidate source ref mismatch")
    require(
        run.get("event") != "push" or source_ref == f"refs/tags/{manifest['version']}",
        "push candidate requires its numeric tag",
    )
    require(run.get("repository", {}).get("full_name") == manifest["repository"], "candidate repository mismatch")
    require(artifact.get("expired") is False, "candidate artifact expired")
    require(artifact.get("workflow_run", {}).get("id") == origin["runId"], "artifact belongs to another run")
    require(
        artifact.get("name") == f"docwen-publication-{origin['runId']}-{origin['runAttempt']}", "artifact name mismatch"
    )
    require(
        bool(re.fullmatch(r"sha256:[0-9a-f]{64}", digest)) and artifact.get("digest") == digest,
        "artifact digest mismatch",
    )
