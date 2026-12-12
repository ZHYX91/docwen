"""Bind a single npm archive to the selected Git tree and its Actions producer."""

from __future__ import annotations

import base64
import hashlib
import io
import re
import subprocess
import tarfile
import zlib
from pathlib import Path
from typing import Any

from scripts.release.publication_contract import (
    LEGACY_SCHEMA,
    SCHEMA,
    PublicationError,
    file_identity,
    parse_object,
    require,
)

CLIENT_ROOT = "packages/machine-client-ts"
CLIENT_NAME = "@zhyx91/docwen-machine-client"
CLIENT_JOB = "Build TypeScript client"
CONFORMANCE = "contracts/conformance-manifest.json"
NATIVE_INPUTS = (
    "uv.lock",
    "release/windows-production-manifest.v1.json",
    "release/linux-production-manifest.v1.json",
    "release/macos-production-manifest.v1.json",
)
CLIENT_INPUTS = (f"{CLIENT_ROOT}/package.json", f"{CLIENT_ROOT}/package-lock.json", CONFORMANCE)
MAX_PACKAGE = 16 * 1024**2
MAX_EXPANDED = 64 * 1024**2
METADATA = {"package/package.json", "package/README.md", "package/LICENSE"}
TRIPLE = r"(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)"
IDENTIFIER = r"(?:0|[1-9][0-9]*|[0-9A-Za-z-]*[a-zA-Z-][0-9A-Za-z-]*)"
SEMVER = rf"{TRIPLE}(?:-{IDENTIFIER}(?:\.{IDENTIFIER})*)?(?:\+[0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*)?"


def client_asset_name(version: object) -> str:
    require(
        isinstance(version, str) and len(version) <= 128 and bool(re.fullmatch(SEMVER, version)),
        "invalid client version",
    )
    return f"zhyx91-docwen-machine-client-{version}.tgz"


def _git(source: Path, *args: str) -> bytes:
    try:
        return subprocess.check_output(["git", "--no-replace-objects", *args], cwd=source, timeout=30)
    except (OSError, subprocess.SubprocessError) as exc:
        raise PublicationError("cannot read committed client inputs") from exc


def _snapshot(source: Path, commit: str) -> tuple[str, dict[str, str]]:
    require(bool(re.fullmatch("[0-9a-f]{40}", commit)), "invalid client source commit")
    tree = _git(source, "rev-parse", "--verify", f"{commit}^{{commit}}^{{tree}}").decode("ascii").strip()
    require(bool(re.fullmatch("[0-9a-f]{40}", tree)), "invalid source tree")
    listing = _git(source, "ls-tree", "-r", "-z", tree, "--", *NATIVE_INPUTS, CLIENT_ROOT, "contracts")
    blobs = {}
    for record in listing.split(b"\0"):
        if record:
            descriptor, path = record.split(b"\t", 1)
            mode, kind, digest = descriptor.split()
            if mode in (b"100644", b"100755") and kind == b"blob":
                blobs[path.decode("utf-8")] = digest.decode("ascii")
    return tree, blobs


def _identity(raw: bytes) -> dict[str, Any]:
    return {"bytes": len(raw), "sha256": hashlib.sha256(raw).hexdigest()}


def read_client_source(source: Path, commit: str) -> dict[str, Any]:
    """Check the actual build inputs against Git blobs, including every listed contract file."""
    tree, blobs = _snapshot(source, commit)
    source = source.resolve(strict=True)

    def checked(name: str) -> bytes:
        path = source / name
        require(name in blobs and path.resolve(strict=True) == path, f"unbound source input: {name}")
        expected = file_identity(path)
        require(0 < expected["bytes"] <= MAX_EXPANDED, f"invalid source size: {name}")
        raw = path.read_bytes()
        require(expected == _identity(raw), f"source changed while reading: {name}")
        oid = hashlib.sha1(f"blob {len(raw)}\0".encode("ascii") + raw, usedforsecurity=False).hexdigest()
        require(oid == blobs[name], f"source input differs from commit: {name}")
        return raw

    raw = {name: checked(name) for name in (*NATIVE_INPUTS, *CLIENT_INPUTS)}
    package, lock, contracts = (parse_object(raw[name]) for name in CLIENT_INPUTS)
    version = package.get("version")
    asset = client_asset_name(version)
    node = package.get("volta", {}).get("node") if isinstance(package.get("volta"), dict) else None
    manager = package.get("packageManager")
    require(isinstance(node, str) and bool(re.fullmatch(TRIPLE, node)), "exact client Node version required")
    require(isinstance(manager, str) and bool(re.fullmatch("npm@" + TRIPLE, manager)), "exact npm version required")
    root = lock.get("packages", {}).get("") if isinstance(lock.get("packages"), dict) else None
    require(isinstance(root, dict), "client lock root missing")
    assert isinstance(root, dict)
    for item in (package, lock, root):
        require(item.get("name") == CLIENT_NAME and item.get("version") == version, "client package/lock mismatch")
    require("engines" not in package and "engines" not in root, "build Node must not constrain the host")
    require(
        package.get("type") == "module" and package.get("license") == root.get("license") == "MIT",
        "MIT ESM client required",
    )
    require(
        package.get("exports") == {".": {"types": "./dist/index.d.ts", "import": "./dist/index.js"}},
        "invalid client exports",
    )
    require(root.get("devDependencies") == package.get("devDependencies"), "client dev lock mismatch")
    require(contracts.get("contract_set") == "docwen.contracts.v1", "invalid conformance manifest")
    scripts = package.get("scripts", {})
    require(
        isinstance(scripts, dict)
        and not set(scripts).intersection({"preinstall", "install", "postinstall", "prepare"}),
        "client installation script",
    )
    for key in (
        "dependencies",
        "optionalDependencies",
        "peerDependencies",
        "bundleDependencies",
        "bundledDependencies",
    ):
        require(not package.get(key) and not root.get(key), "unexpected client runtime dependencies")
    seen: set[str] = set()
    for group in ("schemas", "fixtures"):
        entries = contracts.get(group)
        require(isinstance(entries, list) and bool(entries), f"missing contract {group}")
        assert isinstance(entries, list)
        for entry in entries:
            path = entry.get("path") if isinstance(entry, dict) else None
            require(
                isinstance(path, str)
                and path.startswith(group + "/")
                and "\\" not in path
                and not {"", ".", ".."}.intersection(path.split("/"))
                and path not in seen,
                "invalid or duplicate conformance entry",
            )
            assert isinstance(path, str)
            seen.add(path)
            checked("contracts/" + path)
    metadata = {
        "package/package.json": _identity(raw[CLIENT_INPUTS[0]]),
        "package/README.md": _identity(checked(CLIENT_ROOT + "/README.md")),
        "package/LICENSE": _identity(checked(CLIENT_ROOT + "/LICENSE")),
    }
    modules = set()
    for name in blobs:
        if name.startswith(CLIENT_ROOT + "/src/") and name.endswith(".ts") and not name.endswith(".d.ts"):
            checked(name)
            modules.add("package/dist/" + name.removeprefix(CLIENT_ROOT + "/src/")[:-3])
    checked(CLIENT_ROOT + "/tsconfig.json")
    return {
        "modules": modules,
        "sourceInputs": {name: _identity(data) for name, data in raw.items()},
        "metadata": metadata,
        "client": {
            "name": CLIENT_NAME,
            "version": version,
            "asset": asset,
            "sourceTree": tree,
            "node": node,
            "packageManager": manager,
        },
    }


def verify_files(files: Any, source: dict[str, Any]) -> None:
    require(isinstance(files, dict) and len(files) <= 4096, "invalid client inventory")
    require(
        all(files.get(name) == item for name, item in source["metadata"].items()), "client metadata differs from source"
    )
    modules = source["modules"]
    require(
        "package/dist/index" in modules
        and all(re.fullmatch(r"package/dist/(?:[A-Za-z0-9_-]+/)*[A-Za-z0-9_-]+", name) for name in modules),
        "invalid client module path",
    )
    expected = METADATA | {name + suffix for name in modules for suffix in (".js", ".d.ts")}
    require(
        set(files) == expected and len({name.lower() for name in files}) == len(files),
        "client module inventory mismatch",
    )


def verify_client_archive(path: Path, source: dict[str, Any]) -> dict[str, Any]:
    require(path.name == source["client"]["asset"], "wrong client asset name")
    require(0 < file_identity(path)["bytes"] <= MAX_PACKAGE, "invalid client archive size")
    raw = path.read_bytes()
    files = {}
    try:
        decoder = zlib.decompressobj(16 + zlib.MAX_WBITS)
        data = decoder.decompress(raw, MAX_EXPANDED + 1)
        require(decoder.eof and not decoder.unused_data and len(data) <= MAX_EXPANDED, "invalid client gzip stream")
        with tarfile.open(fileobj=io.BytesIO(data), mode="r:") as archive:
            for member in archive:
                require(
                    member.type in (tarfile.REGTYPE, tarfile.AREGTYPE)
                    and not member.issparse()
                    and not member.linkname,
                    "non-regular client member",
                )
                require(
                    member.name not in files and len(files) < 4096 and 0 < member.size <= MAX_EXPANDED,
                    "duplicate or invalid client member",
                )
                stream = archive.extractfile(member)
                require(stream is not None, "unreadable client member")
                assert stream is not None
                with stream:
                    files[member.name] = _identity(stream.read())
            require(
                len(data) >= archive.offset + 1024 and not any(data[archive.offset :]), "unexpected client tar trailer"
            )
    except (tarfile.TarError, zlib.error, EOFError) as exc:
        raise PublicationError("invalid client archive") from exc
    verify_files(files, source)
    return {"integrity": "sha512-" + base64.b64encode(hashlib.sha512(raw).digest()).decode("ascii"), "files": files}


def check_producer(producer: Any, origin: dict[str, Any]) -> None:
    require(
        isinstance(producer, dict) and set(producer) == {"artifactId", "artifactDigest", "runId", "runAttempt"},
        "invalid client producer",
    )
    for field in ("runId", "runAttempt", "artifactId"):
        require(type(producer[field]) is int and producer[field] > 0, "invalid producer identity")
    require(
        producer["runId"] == origin["runId"] and producer["runAttempt"] <= origin["runAttempt"],
        "client producer origin mismatch",
    )
    digest = producer["artifactDigest"]
    require(
        isinstance(digest, str) and bool(re.fullmatch("sha256:[0-9a-f]{64}", digest)), "invalid client producer digest"
    )


def verify_client_producer(api: Any, manifest: dict[str, Any], jobs: dict[str, Any]) -> None:
    matches = [job for job in jobs["jobs"] if job.get("name") == CLIENT_JOB]
    if manifest["schema"] == LEGACY_SCHEMA:
        require(not matches, "legacy candidate from client production run")
        return
    require(manifest["schema"] == SCHEMA, "unsupported candidate manifest")
    producer = manifest["client"]["producer"]
    check_producer(producer, manifest["origin"])
    require(
        len(matches) == 1
        and matches[0].get("conclusion") == "success"
        and matches[0].get("producer_attempt") == producer["runAttempt"],
        "client producer job mismatch",
    )
    item = api.get(f"/repos/{manifest['repository']}/actions/artifacts/{producer['artifactId']}")
    require(
        item.get("id") == producer["artifactId"]
        and item.get("expired") is False
        and item.get("name") == f"docwen-client-{producer['runId']}-{producer['runAttempt']}"
        and item.get("digest") == producer["artifactDigest"]
        and item.get("workflow_run", {}).get("id") == producer["runId"]
        and item.get("workflow_run", {}).get("head_sha") == manifest["sourceCommit"],
        "client artifact identity mismatch",
    )
