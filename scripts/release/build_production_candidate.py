#!/usr/bin/env python3
"""Build the single manifest-bound Windows production payload.

One build records its actual payload inventory and hashes for candidate transport
and verification. The source checkout is never used as a build/output directory:
a clean local clone is created under the caller-owned work root.
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.metadata
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import tomllib
import zipfile
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from datetime import UTC, datetime
from pathlib import Path, PurePosixPath
from typing import Any, ClassVar

if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts.build.package_readme import copy_package_readmes
from scripts.build.payload_normalization import normalize_packaged_record_files
from scripts.release.publication_client import CLIENT_INPUTS, CLIENT_NAME
from scripts.release.publication_contract import (
    CHECKSUM_NAME,
    PublicationError,
    checked_lock_sha256,
    file_identity,
    parse_object,
    release_asset_names,
)
from tools.run_lease import (
    PRODUCTION_BUILD_OWNER,
    PRODUCTION_OUTPUT_KIND,
    PRODUCTION_OUTPUT_LEASE,
    OwnedRunLease,
    lease_payload,
)

EMPTY_SHA256 = hashlib.sha256(b"").hexdigest()
PRODUCTION_WORK_LEASE = ".docwen-temp-lease.json"
STABLE_SEMVER = re.compile(r"^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$")
SHA256_HEX = re.compile(r"^[0-9a-f]{64}$")
MACHINE_CONTRACT_PATHS = (
    "contracts/schemas/docwen.machine.v2.schema.json",
    "contracts/schemas/docwen.machine.diagnostic_evidence.v1.schema.json",
    "contracts/schemas/docwen.artifact_bundle.v3.schema.json",
    "contracts/schemas/docwen.proofread_report.v2.schema.json",
    "contracts/schemas/docwen.semantic_bibliography.v1.schema.json",
    "contracts/fixtures/invalid/markdown-resource-bindings.bad-mixed.json",
    "contracts/fixtures/invalid/markdown-resource-bindings.stale.json",
    "contracts/fixtures/invalid/markdown-resource-bindings.wrong-kind.json",
    "contracts/fixtures/invalid/markdown-resource-requests.bad-definition.json",
    "contracts/fixtures/invalid/markdown-resource-requests.bad-unknown.json",
    "contracts/fixtures/invalid/markdown-resource-requests.bad-wiki.json",
    "contracts/fixtures/invalid/markdown-resource-requests.cross-segment.json",
    "contracts/fixtures/invalid/markdown-resource-requests.token-digest.json",
    "contracts/fixtures/valid/machine.markdown-bound.response.json",
    "contracts/fixtures/valid/markdown-resource-bindings.json",
    "contracts/fixtures/valid/markdown-resource-bindings.segments.json",
    "contracts/fixtures/valid/markdown-resource-requests.json",
    "contracts/fixtures/valid/markdown-resource-requests.segments.json",
    "contracts/schemas/docwen.markdown_resource_bindings.v1.schema.json",
    "contracts/schemas/docwen.markdown_resource_requests.v1.schema.json",
    "contracts/conformance-manifest.json",
    "contracts/fixtures/invalid/machine.legacy-bundle-producer.trace.json",
    "contracts/fixtures/valid/machine.templates.response.json",
    "contracts/fixtures/invalid/machine.templates.missing-origin.json",
    "contracts/fixtures/invalid/machine.templates.missing-is-default.json",
    "contracts/fixtures/invalid/machine.templates.invalid-origin.json",
    "contracts/fixtures/invalid/machine.templates.invalid-is-default.json",
    "contracts/fixtures/invalid/machine.templates.invalid-id.json",
    "contracts/fixtures/invalid/machine.templates.invalid-target.json",
    "contracts/fixtures/invalid/machine.templates.invalid-path.json",
    "contracts/fixtures/invalid/machine.initialize.legacy-major.json",
    "contracts/fixtures/invalid/machine.initialize.future-minor.json",
    "contracts/fixtures/valid/machine.initialize.v2-1.request.json",
    "contracts/fixtures/valid/semantic-bibliography.rich.json",
    "contracts/fixtures/invalid/semantic-bibliography.unknown-field.json",
    "contracts/fixtures/valid/machine.capability-list.response.json",
    "contracts/fixtures/valid/machine.task-lifecycle.trace.json",
    "contracts/fixtures/valid/machine.markdown-analysis.trace.json",
    "contracts/fixtures/invalid/machine.plan-capability-mismatch.trace.json",
    "contracts/fixtures/invalid/machine.unknown-execute-plan.trace.json",
    "contracts/fixtures/invalid/machine.duplicate-plan-id.trace.json",
    "contracts/fixtures/valid/machine.v4-diagnostic-evidence.trace.json",
    "contracts/fixtures/valid/artifact-bundle.ocr.json",
    "contracts/fixtures/invalid/artifact-bundle.missing-page-fragment-semantics.json",
    "contracts/fixtures/invalid/artifact-bundle.unexpected-page-semantics.json",
    "contracts/fixtures/invalid/artifact-bundle.invalid-page-range.json",
    "contracts/fixtures/invalid/artifact-bundle.page-ordinal-mismatch.json",
    "contracts/fixtures/invalid/artifact-bundle.page-count-mismatch.json",
    "contracts/fixtures/invalid/artifact-bundle.duplicate-page-index.json",
    "contracts/fixtures/invalid/artifact-bundle.incomplete-page-sequence.json",
    "contracts/fixtures/invalid/artifact-bundle.page-source-mismatch.json",
    "contracts/fixtures/invalid/artifact-bundle.resource-page-mismatch.json",
    "contracts/fixtures/invalid/artifact-bundle.page-semantics-unknown-field.json",
    "contracts/fixtures/invalid/artifact-bundle.duplicate-relation-ordinal.json",
    "contracts/fixtures/invalid/machine.dangling-diagnostic-artifact.trace.json",
    "contracts/fixtures/invalid/machine.partial-diagnostic-evidence.json",
    "contracts/fixtures/invalid/machine.duplicate-input-logical-path.trace.json",
    "contracts/fixtures/invalid/machine.input-slot-cardinality-mismatch.trace.json",
    "contracts/fixtures/invalid/machine.input-slot-kind-mismatch.trace.json",
    "contracts/fixtures/invalid/machine.input-slot-media-type-mismatch.trace.json",
    "contracts/fixtures/invalid/machine.invalid-input-logical-path.trace.json",
    "contracts/fixtures/invalid/machine.undeclared-input-role.trace.json",
)
PACKAGED_MSVC_RUNTIME_FILES = (
    ("msvcp140_1.dll", "MSVCP140_1.dll"),
    ("msvcp140.dll", "msvcp140.dll"),
    ("vcruntime140.dll", "vcruntime140.dll"),
    ("vcruntime140_1.dll", "vcruntime140_1.dll"),
)


class ProductionBuildError(RuntimeError):
    pass


def require(condition: bool, message: str) -> None:
    if not condition:
        raise ProductionBuildError(message)


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sha256_lf_source_file(path: Path) -> str:
    """Hash a governed text source using the repository's LF contract."""

    payload = path.read_bytes().replace(b"\r\n", b"\n")
    require(b"\r" not in payload, f"source_contract_bare_carriage_return:{path}")
    return hashlib.sha256(payload).hexdigest()


def canonical_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")) + "\n").encode("utf-8")


def atomic_write(path: Path, payload: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(f".{path.name}.tmp")
    with temporary.open("xb") as stream:
        stream.write(payload)
        stream.flush()
        os.fsync(stream.fileno())
    os.replace(temporary, path)


class _BuildLease(OwnedRunLease):
    """Authority over one exclusively created directory and its original lease."""

    _markers: ClassVar[dict[str, str]] = {
        "production-build-work": PRODUCTION_WORK_LEASE,
        PRODUCTION_OUTPUT_KIND: PRODUCTION_OUTPUT_LEASE,
    }

    @property
    def marker(self) -> Path:
        return self.root / self._markers[self.lease["kind"]]

    @classmethod
    def create(cls, root: Path, *, kind: str) -> _BuildLease:
        marker = root / cls._markers[kind]
        require(root.resolve(strict=False) == root, "build_root_changed")
        root.mkdir(parents=True)
        identity = root.lstat()
        owner = PRODUCTION_BUILD_OWNER
        payload = lease_payload(root, owner=owner, kind=kind)
        content = canonical_bytes(payload)
        require(
            root.resolve(strict=True) == root
            and stat.S_ISDIR(identity.st_mode)
            and not getattr(identity, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
            and identity.st_ino != 0
            and os.path.samestat(identity, root.lstat()),
            "build_root_changed",
        )
        with marker.open("xb") as stream:
            marker_identity = os.fstat(stream.fileno())
            stream.write(content)
            stream.flush()
            os.fsync(stream.fileno())
        captured = cls(root, identity, marker_identity, payload, owner, content)
        captured.verify()
        return captured

    def verify(self) -> None:
        self.check_root()
        current = self.marker.lstat()
        require(
            stat.S_ISREG(current.st_mode)
            and not getattr(current, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
            and current.st_nlink == 1
            and current.st_ino != 0
            and os.path.samestat(current, self.marker_identity)
            and self.marker.read_bytes() == self.marker_content,
            "production_build_lease_changed",
        )

    def finish_work(self, *, keep: bool) -> None:
        self.verify()
        # Retained work must never be visible to automatic success cleanup.
        self.save("retained-manual" if keep else "completed-success")
        if not keep:
            self.remove()

    def remove(self) -> None:
        with self.pin_root():
            self.verify()
            shutil.rmtree(self.root)
        require(not self.root.exists(), "production_build_cleanup_failed")


@dataclass
class _BuildRoots:
    work: _BuildLease | None = None
    output: _BuildLease | None = None
    payload_complete: bool = False


def run(command: Sequence[str], *, cwd: Path, env: dict[str, str] | None = None) -> str:
    completed = subprocess.run(
        command,
        cwd=cwd,
        env=env,
        text=True,
        encoding="utf-8",
        errors="replace",
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        check=False,
    )
    if completed.returncode != 0:
        tail = "\n".join(completed.stdout.splitlines()[-80:])
        raise ProductionBuildError(f"command_failed:{completed.returncode}:{command[0]}\n{tail}")
    return completed.stdout


def git(repo: Path, *args: str) -> str:
    return run(["git", *args], cwd=repo).strip()


def read_manifest(path: Path) -> dict[str, Any]:
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ProductionBuildError("production_manifest_unreadable") from exc
    require(isinstance(value, dict), "production_manifest_not_object")
    require(value.get("schemaVersion") == 1, "production_manifest_schema_version")
    require(value.get("manifestId") == "docwen-windows-production", "production_manifest_id")
    build = value.get("build")
    require(isinstance(build, dict) and build.get("network") == "offline", "production_network_must_be_offline")
    return value


def verify_machine_contract_files(repo: Path, contracts: dict[str, Any]) -> dict[str, str]:
    """Verify the D2 machine contract closure pinned by the release policy.

    The list is intentionally exact and ordered.  A production build must not
    silently omit a negative trace or accept a different machine contract set.
    """

    items = contracts.get("machineContractFiles")
    if not isinstance(items, list):
        raise ProductionBuildError("machine_contract_files_missing")
    require(len(items) == len(MACHINE_CONTRACT_PATHS), "machine_contract_files_count")
    hashes: dict[str, str] = {}
    for expected_path, item in zip(MACHINE_CONTRACT_PATHS, items, strict=True):
        require(isinstance(item, dict), f"machine_contract_file_invalid:{expected_path}")
        require(item.get("path") == expected_path, f"machine_contract_file_path_drift:{expected_path}")
        expected_hash = item.get("sha256")
        require(
            isinstance(expected_hash, str) and SHA256_HEX.fullmatch(expected_hash) is not None,
            f"machine_contract_file_hash_invalid:{expected_path}",
        )
        path = repo / expected_path
        require(path.is_file(), f"machine_contract_file_missing:{expected_path}")
        actual = sha256_lf_source_file(path)
        require(actual == expected_hash, f"source_contract_hash_mismatch:{expected_path}")
        hashes[expected_path] = actual
    return hashes


def verify_source_contracts(repo: Path, manifest: dict[str, Any], *, commit: str = "HEAD") -> dict[str, str]:
    product = manifest["product"]
    version = product["version"]
    require(
        isinstance(version, str) and STABLE_SEMVER.fullmatch(version) is not None, "product_version_not_stable_semver"
    )
    require(product["releaseTagFormat"] == "{version}", "release_tag_must_not_use_v_prefix")
    require(manifest["build"]["mode"] == "pure-python", "production_build_mode_must_be_pure_python")
    require(manifest["build"]["reproducibilityEpoch"] == 1704067200, "reproducibility_epoch_drift")
    require(
        manifest["target"] == {"os": "windows", "arch": "x86_64", "platformTag": "win-x64"}, "production_target_drift"
    )
    for relative in manifest["sourceContracts"]["versionProjectionPaths"]:
        data = tomllib.loads((repo / relative).read_text(encoding="utf-8"))
        require(data["project"]["version"] == version, f"version_projection_mismatch:{relative}")
    hashes: dict[str, str] = {}
    contracts = manifest["sourceContracts"]
    for item in [contracts["protocol"], contracts["schema"], *contracts["fixtures"]]:
        path = repo / item["path"]
        actual = sha256_lf_source_file(path)
        require(actual == item["sha256"], f"source_contract_hash_mismatch:{item['path']}")
        hashes[item["path"]] = actual
    hashes.update(verify_machine_contract_files(repo, contracts))
    try:
        hashes["uv.lock"] = checked_lock_sha256(repo, commit=commit)
    except PublicationError as exc:
        raise ProductionBuildError(str(exc)) from exc
    protocol_source = (repo / contracts["protocol"]["path"]).read_text(encoding="utf-8")
    match = re.search(r"^PROTOCOL_VERSION\s*=\s*(\d+)\s*$", protocol_source, re.MULTILINE)
    require(
        match is not None and int(match.group(1)) == product["cliJsonProtocolVersion"],
        "cli_json_protocol_projection_mismatch",
    )
    # The client has its own version and producer. Only the release inventory
    # is projected into the Windows policy; the offline ZIP remains unchanged.
    try:
        inputs = []
        for name in CLIENT_INPUTS[:2]:
            raw = subprocess.check_output(
                ["git", "--no-replace-objects", "cat-file", "blob", f"{commit}:{name}"], cwd=repo, timeout=30
            )
            hashes[name] = hashlib.sha256(raw).hexdigest()
            require(file_identity(repo / name)["sha256"] == hashes[name], f"source_contract_hash_mismatch:{name}")
            inputs.append(parse_object(raw))
        package, lock = inputs
        client_version = package.get("version")
        require(isinstance(client_version, str), "client_version_missing")
        assert isinstance(client_version, str)
        lock_root = lock.get("packages", {}).get("") if isinstance(lock.get("packages"), dict) else None
        for item in (package, lock, lock_root):
            require(
                isinstance(item, dict) and item.get("name") == CLIENT_NAME and item.get("version") == client_version,
                "client_version_projection_mismatch",
            )
        expected_assets = [*release_asset_names(version, client_version), CHECKSUM_NAME]
    except (OSError, ValueError, PublicationError, subprocess.SubprocessError) as exc:
        raise ProductionBuildError("invalid_client_release_inputs") from exc
    require(manifest["releaseAssetAllowlist"] == expected_assets, "release_asset_allowlist_drift")
    require(manifest["channels"]["offlineZip"]["assetName"] == expected_assets[0], "offline_asset_name_drift")
    return hashes


def _verify_toolchain(manifest: dict[str, Any], python: Path, uv: Path) -> tuple[dict[str, str], Path]:
    expected_python = manifest["toolchain"]["python"]
    probe_source = (
        "import json, platform, sys; "
        "print(json.dumps({"
        "'implementation': platform.python_implementation(), "
        "'version': platform.python_version(), "
        "'arch': platform.machine(), "
        "'executable': sys.executable, "
        "'baseExecutable': sys._base_executable"
        "}, sort_keys=True))"
    )
    try:
        python_probe = json.loads(run([str(python), "-I", "-c", probe_source], cwd=python.parent))
        require(
            isinstance(python_probe, dict)
            and set(python_probe) == {"arch", "baseExecutable", "executable", "implementation", "version"}
            and all(isinstance(value, str) and value for value in python_probe.values()),
            "python_runtime_probe_invalid",
        )
        reported_python = Path(python_probe["executable"]).resolve(strict=True)
        base_python = Path(python_probe["baseExecutable"]).resolve(strict=True)
    except (json.JSONDecodeError, OSError, TypeError) as exc:
        raise ProductionBuildError("python_runtime_probe_invalid") from exc
    require(python.samefile(reported_python), "python_executable_identity_mismatch")
    base_metadata = base_python.lstat()
    reparse_flag = int(getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0))
    require(
        stat.S_ISREG(base_metadata.st_mode)
        and not base_python.is_symlink()
        and not (reparse_flag and int(getattr(base_metadata, "st_file_attributes", 0)) & reparse_flag),
        "python_base_executable_not_regular",
    )
    require(python_probe["implementation"] == expected_python["implementation"], "python_implementation_mismatch")
    require(python_probe["version"] == expected_python["fullVersion"], "python_version_mismatch")
    python_hash = sha256_file(base_python)
    require(python_hash == expected_python["baseExecutableSha256"], "python_base_executable_hash_mismatch")
    require(python_probe["arch"].lower() in {"amd64", "x86_64"}, "python_arch_mismatch")
    uv_text = run([str(uv), "--version"], cwd=Path.cwd()).strip()
    expected_uv = manifest["toolchain"]["uv"]
    require(f"uv {expected_uv['version']} ({expected_uv['build']} " in uv_text, "uv_version_mismatch")
    require(sha256_file(uv) == expected_uv["binarySha256"], "uv_binary_hash_mismatch")
    require(
        importlib.metadata.version("pyinstaller") == manifest["toolchain"]["pyinstallerVersion"],
        "pyinstaller_version_mismatch",
    )
    return {"pythonBaseExecutable": python_hash, "uv": sha256_file(uv)}, base_python


def verify_toolchain(manifest: dict[str, Any], python: Path, uv: Path) -> dict[str, str]:
    hashes, _base_python = _verify_toolchain(manifest, python, uv)
    return hashes


def sync_project_environment(uv: Path, clone: Path, base_python: Path, env: dict[str, str]) -> Path:
    """Create the build environment from the exact verified base interpreter."""

    run(
        [
            str(uv),
            "sync",
            "--python",
            str(base_python),
            "--frozen",
            "--offline",
            "--extra",
            "dev",
        ],
        cwd=clone,
        env=env,
    )
    clone_python = clone / ".venv" / "Scripts" / "python.exe"
    require(clone_python.is_file(), "clone_python_missing")
    clone_base_text = run(
        [str(clone_python), "-I", "-c", "import sys; print(sys._base_executable)"],
        cwd=clone,
        env=env,
    ).strip()
    try:
        clone_base = Path(clone_base_text).resolve(strict=True)
    except OSError as exc:
        raise ProductionBuildError("clone_python_base_probe_invalid") from exc
    require(base_python.samefile(clone_base), "clone_python_base_identity_mismatch")
    return clone_python


def windows_build_environment(env: dict[str, str], clone_python: Path, base_python: Path) -> dict[str, str]:
    """Remove incidental developer and runner tools from PyInstaller's DLL search path."""

    try:
        system_root_value = env.get("SYSTEMROOT") or env["SystemRoot"]
        system_root = Path(system_root_value).resolve(strict=True)
        system32 = (system_root / "System32").resolve(strict=True)
        clone_scripts = clone_python.parent.resolve(strict=True)
        base_root = base_python.parent.resolve(strict=True)
    except (KeyError, OSError) as exc:
        raise ProductionBuildError("windows_build_path_invalid") from exc
    sanitized = dict(env)
    sanitized["PATH"] = ";".join(str(path) for path in (clone_scripts, base_root, system32, system_root))
    return sanitized


def capture_payload(payload: Path) -> list[dict[str, object]]:
    require(payload.is_dir(), "payload_missing")
    rows: list[dict[str, object]] = []
    folded: dict[str, str] = {}

    def fail(error: OSError) -> None:
        raise error

    require(not payload.is_symlink() and not payload.is_junction(), "payload_root_link_forbidden")
    entries: list[Path] = []
    for current, directories, files in os.walk(payload, followlinks=False, onerror=fail):
        for name in directories + files:
            entry = Path(current) / name
            require(not entry.is_junction(), f"payload_link_forbidden:{entry.relative_to(payload)}")
            entries.append(entry)
    for path in sorted(entries, key=lambda item: item.relative_to(payload).as_posix().encode("utf-8")):
        relative = path.relative_to(payload).as_posix()
        require(not path.is_symlink(), f"payload_link_forbidden:{relative}")
        require(path.is_file() or path.is_dir(), f"payload_nonregular_forbidden:{relative}")
        folded_relative = relative.casefold()
        require(
            not (folded_relative.startswith("_internal/api-ms-win-") and folded_relative.endswith(".dll")),
            f"payload_host_api_set_forbidden:{relative}",
        )
        require(folded_relative != "_internal/ucrtbase.dll", f"payload_host_ucrt_forbidden:{relative}")
        key = relative.casefold()
        require(
            key not in folded or folded[key] == relative, f"payload_casefold_collision:{folded.get(key)}:{relative}"
        )
        folded[key] = relative
        if path.is_file():
            rows.append(
                {
                    "path": relative,
                    "bytes": path.stat().st_size,
                    "sha256": sha256_file(path),
                    "executable": relative in {"DocWen.exe", "DocWenCLI.exe"},
                }
            )
    require(
        {row["path"] for row in rows}.issuperset({"DocWen.exe", "DocWenCLI.exe"}), "payload_root_executables_missing"
    )
    require(
        not any(str(row["path"]).startswith("assets/screenshots/") for row in rows), "payload_screenshots_forbidden"
    )
    return rows


def normalize_packaged_msvc_runtime(payload: Path, dependency_root: Path) -> dict[str, object]:
    """Replace host-selected MSVC runtime files with locked wheel copies.

    PyInstaller resolves these four DLLs through the Windows loader search
    path.  A host Visual C++ Runtime update can therefore change an otherwise
    manifest-bound payload.  The locked pikepdf wheel ships the same runtime
    closure, so use those files as the deterministic source and record their
    exact hashes in the candidate payload manifest.
    """

    internal = payload / "_internal"
    pairs: list[tuple[Path, Path, str]] = []
    for source_name, target_name in PACKAGED_MSVC_RUNTIME_FILES:
        source = dependency_root / source_name
        target = internal / target_name
        require(source.is_file() and not source.is_symlink(), f"packaged_msvc_runtime_source_missing:{source_name}")
        require(target.is_file() and not target.is_symlink(), f"packaged_msvc_runtime_target_missing:{target_name}")
        pairs.append((source, target, target_name))

    files: list[dict[str, object]] = []
    for source, target, target_name in pairs:
        shutil.copyfile(source, target)
        files.append(
            {
                "path": f"_internal/{target_name}",
                "bytes": target.stat().st_size,
                "sha256": sha256_file(target),
            }
        )
    return {"sourcePackage": "pikepdf", "files": files}


def _captured_bytes(path: Path, row: dict[str, object]) -> bytes:
    size = row["bytes"]
    if type(size) is not int or size < 0:
        raise ProductionBuildError(f"invalid_payload_size:{row['path']}")
    with path.open("rb") as stream:
        data = stream.read(size + 1)
    require(
        len(data) == size and hashlib.sha256(data).hexdigest() == row["sha256"],
        f"payload_changed_after_capture:{row['path']}",
    )
    return data


def deterministic_zip(payload: Path, destination: Path, rows: Iterable[dict[str, object]], epoch: int) -> None:
    timestamp = datetime.fromtimestamp(max(epoch, 315532800), tz=UTC)
    date_time = (
        timestamp.year,
        timestamp.month,
        timestamp.day,
        timestamp.hour,
        timestamp.minute,
        timestamp.second - timestamp.second % 2,
    )
    with zipfile.ZipFile(
        destination, "x", compression=zipfile.ZIP_DEFLATED, compresslevel=9, strict_timestamps=True
    ) as archive:
        archive.comment = b""
        for row in rows:
            relative = str(row["path"])
            info = zipfile.ZipInfo(relative, date_time=date_time)
            info.create_system = 3
            mode = 0o755 if bool(row["executable"]) else 0o644
            info.external_attr = (stat.S_IFREG | mode) << 16
            info.compress_type = zipfile.ZIP_DEFLATED
            info.flag_bits |= 0x800
            archive.writestr(
                info,
                _captured_bytes(payload / PurePosixPath(relative), row),
                compress_type=zipfile.ZIP_DEFLATED,
                compresslevel=9,
            )


def _build(args: argparse.Namespace, roots: _BuildRoots) -> dict[str, Any]:
    repo = args.repo.resolve(strict=True)
    manifest_path = args.manifest.resolve(strict=True)
    for path in (args.output_root, args.work_root):
        require(not path.is_symlink() and not path.is_junction(), "build_root_link_rejected")
        if os.name == "nt":
            require(
                not path.drive.startswith(("\\\\?\\", "\\\\.\\"))
                and all(part == ".." or not part.endswith((" ", ".")) for part in path.parts),
                "build_root_alias_rejected",
            )
    output = args.output_root.resolve(strict=False)
    work = args.work_root.resolve(strict=False)
    require(not output.is_relative_to(work) and not work.is_relative_to(output), "build_roots_overlap")
    require(not output.exists(), "output_root_already_exists")
    require(not work.exists(), "work_root_already_exists")
    require(repo not in output.parents and repo != output, "output_root_inside_source")
    require(repo not in work.parents and repo != work, "work_root_inside_source")
    manifest = read_manifest(manifest_path)
    require(git(repo, "status", "--porcelain=v2") == "", "source_must_be_clean")
    commit = git(repo, "rev-parse", "HEAD")
    tree = git(repo, "rev-parse", "HEAD^{tree}")
    epoch = int(git(repo, "show", "-s", "--format=%ct", "HEAD"))
    reproducibility_epoch = int(manifest["build"]["reproducibilityEpoch"])
    source_hashes = verify_source_contracts(repo, manifest, commit=commit)
    tool_hashes, base_python = _verify_toolchain(
        manifest,
        args.python.resolve(strict=True),
        args.uv.resolve(strict=True),
    )
    # The toolchain probes can take time. Check both slots again before writing
    # either, while still relying on exclusive mkdir for the final acquisition.
    for root in (output, work):
        if os.path.lexists(root):
            raise FileExistsError(root)
    roots.output = _BuildLease.create(output, kind=PRODUCTION_OUTPUT_KIND)
    roots.work = _BuildLease.create(work, kind="production-build-work")
    clone = work / "source"
    run(["git", "clone", "--local", "--no-hardlinks", "--no-checkout", str(repo), str(clone)], cwd=work)
    run(["git", "checkout", "--detach", commit], cwd=clone)
    require(
        git(clone, "rev-parse", "HEAD") == commit and git(clone, "rev-parse", "HEAD^{tree}") == tree,
        "clone_identity_mismatch",
    )
    require(sha256_file(clone / "uv.lock") == source_hashes["uv.lock"], "source_contract_hash_mismatch:uv.lock")
    env = dict(os.environ)
    env.update(
        {
            "PYTHONHASHSEED": "0",
            "TZ": "UTC",
            "DOCWEN_GUI_DISABLE_STATE_SAVE": "1",
            "SOURCE_DATE_EPOCH": str(reproducibility_epoch),
            "UV_OFFLINE": "1",
        }
    )
    clone_python = sync_project_environment(args.uv, clone, base_python, env)
    build_env = windows_build_environment(env, clone_python, base_python)
    build_log = run(
        [
            str(clone_python),
            "scripts/build/build.py",
            "--skip-cython",
            "--version",
            manifest["product"]["version"],
            "--source-commit",
            commit,
        ],
        cwd=clone,
        env=build_env,
    )
    evidence = output / "evidence"
    evidence.mkdir()
    atomic_write(evidence / "primitive-build.log", build_log.encode("utf-8"))
    deploy = clone / "dist" / f"DocWen_v{manifest['product']['version']}_win-x64"
    require(deploy.is_dir(), "unified_deploy_directory_missing")
    payload = output / "payload"
    shutil.copytree(deploy, payload, ignore=shutil.ignore_patterns("screenshots"))
    source_notice = payload / "SOURCE_CODE.txt"
    require(
        source_notice.is_file() and f"/archive/{commit}.tar.gz" in source_notice.read_text(encoding="utf-8"),
        "production_source_notice_mismatch",
    )
    readmes = [clone / "README.md", *sorted(clone.glob(manifest["payload"]["readmeSourceGlob"]))]
    copy_package_readmes(readmes, clone, payload, commit)
    msvc_runtime_normalization = normalize_packaged_msvc_runtime(
        payload,
        clone / ".venv" / "Lib" / "site-packages" / "pikepdf",
    )
    record_normalization = normalize_packaged_record_files(payload)
    rows = capture_payload(payload)
    zip_path = output / manifest["channels"]["offlineZip"]["assetName"]
    deterministic_zip(payload, zip_path, rows, reproducibility_epoch)
    payload_manifest = {"schemaVersion": 1, "files": rows}
    payload_manifest_bytes = canonical_bytes(payload_manifest)
    atomic_write(evidence / "payload-manifest.json", payload_manifest_bytes)
    resolved = {
        "schemaVersion": 1,
        "classification": "PRODUCTION_PAYLOAD_VERIFIED",
        "version": manifest["product"]["version"],
        "source": {
            "commit": commit,
            "tree": tree,
            "commitEpoch": epoch,
            "reproducibilityEpoch": reproducibility_epoch,
            "emptyStatusSha256": EMPTY_SHA256,
        },
        "policyManifest": {
            "path": manifest_path.relative_to(repo).as_posix(),
            "sha256": sha256_file(manifest_path),
            "gitBlob": git(repo, "hash-object", str(manifest_path)),
        },
        "sourceContracts": source_hashes,
        "toolchain": tool_hashes,
        "payloadManifestSha256": hashlib.sha256(payload_manifest_bytes).hexdigest(),
        "packagedMsvcRuntimeNormalization": msvc_runtime_normalization,
        "packagedRecordNormalization": record_normalization,
        "offlineZip": {"name": zip_path.name, "bytes": zip_path.stat().st_size, "sha256": sha256_file(zip_path)},
    }
    resolved_bytes = canonical_bytes(resolved)
    atomic_write(evidence / "resolved-build-inputs.json", resolved_bytes)
    require(git(repo, "status", "--porcelain=v2") == "", "source_changed_during_build")
    roots.output.verify()
    # Cleanup still gates publication, but can no longer discard the verified
    # archive and evidence if closing the work lease fails.
    roots.payload_complete = True
    roots.work.finish_work(keep=getattr(args, "keep_work_root", False))
    roots.work = None
    roots.output.verify()
    roots.output.marker.unlink()
    roots.output = None
    print(json.dumps(resolved, ensure_ascii=False, sort_keys=True, separators=(",", ":")))
    return resolved


def _close_failed_build(roots: _BuildRoots, error: BaseException) -> None:
    outcome = "retained-interrupted" if isinstance(error, (KeyboardInterrupt, SystemExit)) else "retained-failure"
    if roots.work is not None:
        try:
            roots.work.verify()
            state = outcome
            if roots.payload_complete:
                state = "retained-cleanup-failure"
                roots.work.lease["outcome"] = "completed-success"
            roots.work.lease["error"] = f"{type(error).__name__}:{error}"
            roots.work.save(state)
        except (OSError, ValueError, ProductionBuildError) as cleanup_error:
            error.add_note(f"production work lease finalization failed: {cleanup_error}")
            if roots.payload_complete:
                # Recursive deletion may already have removed the marker.
                # Outside the pin, never recreate it in a possibly new root.
                roots.work.record_recovery(
                    error, "cleanup-recording", outcome="completed-success", recording_error=cleanup_error
                )

    if roots.output is not None:
        try:
            if roots.payload_complete:
                roots.output.verify()
                roots.output.lease.update(outcome="completed-success", error=f"{type(error).__name__}:{error}")
                roots.output.save("retained-cleanup-failure")
            else:
                roots.output.remove()
        except (OSError, ValueError, ProductionBuildError) as cleanup_error:
            error.add_note(f"production output finalization failed: {cleanup_error}")
            # Even an incomplete output can lose its marker during recursive removal.
            # Preserve the original identity outside the tree without adopting a replacement.
            roots.output.record_recovery(
                error,
                "cleanup-recording",
                outcome="completed-success" if roots.payload_complete else outcome,
                recording_error=cleanup_error,
                execution_error=None if roots.payload_complete else error,
            )


def build(args: argparse.Namespace) -> dict[str, Any]:
    roots = _BuildRoots()
    try:
        return _build(args, roots)
    except BaseException as error:
        _close_failed_build(roots, error)
        raise


def parser() -> argparse.ArgumentParser:
    result = argparse.ArgumentParser(description=__doc__)
    result.add_argument("--repo", type=Path, required=True)
    result.add_argument("--manifest", type=Path, required=True)
    result.add_argument("--python", type=Path, required=True)
    result.add_argument("--uv", type=Path, required=True)
    result.add_argument("--output-root", type=Path, required=True)
    result.add_argument("--work-root", type=Path, required=True)
    result.add_argument(
        "--keep-work-root",
        action="store_true",
        help="Keep the owned production build work root after a successful build.",
    )
    return result


def main(argv: Sequence[str] | None = None) -> int:
    try:
        build(parser().parse_args(argv))
        return 0
    except (ProductionBuildError, OSError, KeyError, TypeError, ValueError) as exc:
        print(f"production build failed closed: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
