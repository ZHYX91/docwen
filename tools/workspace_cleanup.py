from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import threading
from collections.abc import Iterator, Sequence
from contextlib import ExitStack, contextmanager
from dataclasses import dataclass
from datetime import UTC, datetime, timedelta
from pathlib import Path
from typing import Any, NoReturn

if __package__ in {None, ""}:
    _BOOTSTRAP_ROOT = Path(__file__).resolve().parents[1]
    if str(_BOOTSTRAP_ROOT) not in sys.path:
        sys.path.insert(0, str(_BOOTSTRAP_ROOT))

from tools import process_identity
from tools.housekeeping_journal import ApplyJournal, exclusive_apply
from tools.recycle_payload import plain_reader, require_payload_identity, snapshot_payload
from tools.run_lease import (
    PRODUCTION_BUILD_OWNER,
    PRODUCTION_OUTPUT_KIND,
    PRODUCTION_OUTPUT_LEASE,
    STATES,
    manual_retention_observation,
    remove_owned_readonly_file,
)
from tools.windows_short_path import ShortPathDriveError, unmount_short_drive
from tools.workspace_root import WORKSPACE_ROOT_ENV as _WORKSPACE_ROOT_ENV
from tools.workspace_root import is_governed_workspace_root, registered_repositories, resolve_workspace_root

LEASE_NAME = ".docwen-temp-lease.json"
PRODUCTION_WORK_KIND = "production-build-work"
_PRODUCTION_OWNERS = {
    PRODUCTION_WORK_KIND: PRODUCTION_BUILD_OWNER,
    PRODUCTION_OUTPUT_KIND: PRODUCTION_BUILD_OWNER,
    "msix-build-work": "docwen.release.msix",
    "msix-publication": "docwen.release.msix",
    "macos-package": "docwen.release.macos",
    "macos-publication": "docwen.release.macos",
    "macos-candidate": "docwen.release.macos",
    "portable-smoke": "docwen.release.windows",
    "packaged-gui-verification": "docwen.release.verify-packaged-gui",
}
_REVIEW_OUTPUTS = (PRODUCTION_OUTPUT_KIND, "msix-publication", "macos-publication", "macos-candidate")
PLAN_SCHEMA = "docwen.housekeeping-plan.v1"
WORKSPACE_ROOT_ENV = _WORKSPACE_ROOT_ENV
DEFAULT_FAILURE_TTL = timedelta(hours=72)
DEFAULT_FAILURE_MAX_PER_KIND = 2
MANAGED_ROOT_NAMES = ("temp", "build")
PROTECTED_WORKSPACE_ROOT_NAMES = (
    "acceptance",
    "artifacts",
    "backups",
    "tools",
    "quarantine",
)
DEPENDENCY_DIRECTORY_NAMES = frozenset({".venv", "node_modules"})
SUCCESS_STATES = frozenset({"clean", "completed", "completed-success", "success", "succeeded"})
FAILURE_STATES = frozenset(
    {
        "failed",
        "failure",
        "interrupted",
        "retained-cleanup-failure",
        "retained-failure",
        "retained-interrupted",
    }
)
ABANDONED_STATES = frozenset({"active"})


class HousekeepingError(ValueError):
    """A housekeeping plan or target failed a safety boundary."""


def _absolute(path: Path) -> Path:
    return Path(os.path.abspath(os.fspath(path)))


def _is_reparse(metadata: os.stat_result) -> bool:
    flag = int(getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0))
    return bool(flag and int(getattr(metadata, "st_file_attributes", 0)) & flag)


def _is_link_or_reparse(metadata: os.stat_result) -> bool:
    return stat.S_ISLNK(metadata.st_mode) or _is_reparse(metadata)


def _is_within(path: Path, parent: Path) -> bool:
    absolute_path = _absolute(path)
    absolute_parent = _absolute(parent)
    return absolute_path == absolute_parent or absolute_parent in absolute_path.parents


def _chain_is_plain(path: Path, *, boundary: Path) -> bool:
    current = _absolute(path)
    stop = _absolute(boundary)
    while True:
        metadata = current.lstat()
        if _is_link_or_reparse(metadata):
            return False
        if current == stop:
            return True
        parent = current.parent
        if parent == current:
            return False
        current = parent


def _raise_walk_error(error: OSError) -> NoReturn:
    raise error


def _read_json_object(path: Path) -> dict[str, Any]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(payload, dict):
        raise HousekeepingError(f"json_object_required:{path}")
    return payload


def _canonical_json(payload: object) -> bytes:
    return json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")


def _sha256_bytes(payload: bytes) -> str:
    return hashlib.sha256(payload).hexdigest()


@dataclass(frozen=True)
class _LeaseRead:
    root: Path
    boundary: Path
    payload: dict[str, Any]
    sha256: str
    root_id: tuple[int, int]
    marker_id: tuple[int, int]

    def verify(self, identity: dict[str, Any], lease: dict[str, Any]) -> None:
        if (
            self.sha256 != lease["sha256"]
            or self.root_id != (identity["rootDevice"], identity["rootInode"])
            or self.marker_id != (lease["markerDevice"], lease["markerInode"])
        ):
            raise HousekeepingError(f"automatic_root_lease_changed:{self.root}")


def _valid_lease_pid(pid: object) -> bool:
    return type(pid) is int and pid > 0


def _read_lease(marker: Path, *, temp_root: Path) -> _LeaseRead:
    runtime_root = marker.parent
    if not _chain_is_plain(runtime_root, boundary=temp_root):
        raise ValueError("linked_or_reparse_path")
    root_stat = runtime_root.lstat()
    metadata = marker.lstat()
    if _is_link_or_reparse(metadata) or not stat.S_ISREG(metadata.st_mode):
        raise HousekeepingError(f"unsafe_lease_marker:{marker}")
    with plain_reader(marker, metadata) as stream:
        raw = stream.read()
    payload = json.loads(raw.decode("utf-8"))
    if not isinstance(payload, dict) or payload.get("schemaVersion") != 1:
        raise ValueError("invalid_schema")
    if not str(payload.get("owner", "")).startswith("docwen."):
        raise ValueError("foreign_owner")
    if payload.get("root") != str(runtime_root.resolve(strict=True)):
        raise ValueError("root_mismatch")
    if not _valid_lease_pid(payload.get("pid")):
        raise HousekeepingError(f"invalid_lease_pid:{marker}")
    return _LeaseRead(
        runtime_root,
        temp_root,
        payload,
        _sha256_bytes(raw),
        (root_stat.st_dev, root_stat.st_ino),
        (metadata.st_dev, metadata.st_ino),
    )


def _created_at(payload: dict[str, Any]) -> datetime:
    value = payload.get("createdAt")
    if not isinstance(value, str):
        raise ValueError("created_at_missing")
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.tzinfo is None:
        raise ValueError("created_at_timezone_missing")
    return parsed.astimezone(UTC)


def _process_alive(pid: object) -> bool:
    return process_identity.observe(pid).alive


def _lease_process_alive(lease: dict[str, Any]) -> bool:
    if lease.get("processIdentity") is None:
        return _process_alive(lease.get("pid"))
    return process_identity.owner_alive(lease.get("pid"), lease.get("processIdentity"))


def _lease_markers(temp_root: Path, *, errors: list[dict[str, str]] | None = None) -> list[Path]:
    markers: list[Path] = []

    def record_walk_error(error: OSError) -> None:
        if errors is not None:
            errors.append({"path": str(getattr(error, "filename", temp_root)), "reason": str(error)})

    for current, directories, files in os.walk(
        temp_root,
        topdown=True,
        followlinks=False,
        onerror=record_walk_error,
    ):
        current_path = Path(current)
        safe_directories: list[str] = []
        for name in sorted(directories):
            child = current_path / name
            if name.casefold() == ".workspace" or (
                name.casefold() == "runtime" and (child / "workspace.json").exists()
            ):
                if errors is not None:
                    errors.append({"path": str(child), "reason": "nested_workspace_boundary"})
                continue
            try:
                metadata = child.lstat()
            except OSError as error:
                record_walk_error(error)
                continue
            if not _is_link_or_reparse(metadata):
                safe_directories.append(name)
        directories[:] = safe_directories
        if PRODUCTION_OUTPUT_LEASE in directories + files:
            # Production output can contain a complete archive retained after
            # a failed close. Never infer automatic retirement from its age.
            directories[:] = []
            try:
                lease = _snapshot_lease(current_path / PRODUCTION_OUTPUT_LEASE, root=current_path)
                reason = "owner_process_alive" if _lease_process_alive(lease) else "production_output_requires_review"
            except (OSError, ValueError) as error:
                reason = str(error)
            if errors is not None:
                errors.append({"path": str(current_path), "reason": reason})
        elif LEASE_NAME in files:
            markers.append(current_path / LEASE_NAME)
            directories[:] = []
    return sorted(markers, key=lambda path: os.path.normcase(str(path)))


def _windows_extended_path(path: Path) -> str:
    absolute = os.path.abspath(os.fspath(path))
    if os.name != "nt" or absolute.startswith("\\\\?\\"):
        return absolute
    if absolute.startswith("\\\\"):
        return f"\\\\?\\UNC\\{absolute[2:]}"
    return f"\\\\?\\{absolute}"


def _logical_path(path: str | Path) -> Path:
    """Return a normal absolute path after extended-length Windows I/O."""

    value = os.fspath(path)
    if os.name != "nt":
        return Path(value)
    if value.startswith("\\\\?\\UNC\\"):
        return Path(f"\\\\{value[8:]}")
    if value.startswith("\\\\?\\"):
        return Path(value[4:])
    return Path(value)


def cleanup(*, workspace_root: Path, max_age: timedelta, apply: bool, now: datetime | None = None) -> dict[str, Any]:
    """Return the legacy lease preview without mutating the workspace.

    Direct mutation used to be available through ``apply=True``. Housekeeping now
    requires a saved, fingerprinted plan, so callers must use
    :func:`apply_saved_plan` instead. The preview shape remains compatible with
    older QA and operator checks.
    """

    if apply:
        raise HousekeepingError("direct_apply_disabled_use_saved_plan")
    workspace = _absolute(workspace_root)
    temp_root = workspace / "temp"
    result: dict[str, Any] = {
        "schemaVersion": 1,
        "workspaceRoot": str(workspace),
        "tempRoot": str(temp_root),
        "mode": "dry-run",
        "eligible": [],
        "removed": [],
        "skipped": [],
    }
    if not temp_root.exists():
        return result
    if not temp_root.is_dir() or not _chain_is_plain(temp_root, boundary=workspace):
        raise ValueError(f"unsafe_temp_root:{temp_root}")
    current_time = (now or datetime.now(UTC)).astimezone(UTC)
    scan_observations: list[dict[str, str]] = []
    markers = _lease_markers(temp_root, errors=scan_observations)
    result["skipped"].extend(scan_observations)
    for marker in markers:
        try:
            discovered = _read_lease(marker, temp_root=temp_root)
            runtime_root, payload = discovered.root, discovered.payload
            if runtime_root == temp_root:
                raise HousekeepingError(f"managed_root_forbidden:{runtime_root}")
            age = current_time - _created_at(payload)
            if age < max_age:
                result["skipped"].append({"path": str(runtime_root), "reason": "not_expired"})
                continue
            if _lease_process_alive(payload):
                result["skipped"].append({"path": str(runtime_root), "reason": "owner_process_alive"})
                continue
            _validate_target_chain(runtime_root, boundary=temp_root)
            _assert_no_pending_run_recovery(runtime_root)
            _check_plan_leases(runtime_root, _snapshot_tree(runtime_root), source="lease-policy", discovery=discovered)
            result["eligible"].append(str(runtime_root))
        except (OSError, ValueError, json.JSONDecodeError) as error:
            result["skipped"].append({"path": str(marker.parent), "reason": str(error)})
    return result


def retention_decision(
    *,
    state: object,
    age: timedelta,
    same_kind_rank: int,
    failure_ttl: timedelta = DEFAULT_FAILURE_TTL,
    failure_max_per_kind: int = DEFAULT_FAILURE_MAX_PER_KIND,
) -> dict[str, object]:
    """Return the deterministic retention decision for one dead leased root."""

    if failure_ttl < timedelta(0):
        raise HousekeepingError("failure_ttl_must_be_non_negative")
    if failure_max_per_kind < 0:
        raise HousekeepingError("failure_max_per_kind_must_be_non_negative")
    if same_kind_rank < 0:
        raise HousekeepingError("same_kind_rank_must_be_non_negative")
    normalized_state = str(state or "").strip().casefold()
    if normalized_state in SUCCESS_STATES:
        return {"eligible": True, "reason": "success_scratch"}
    is_failure = normalized_state in FAILURE_STATES
    is_abandoned = normalized_state in ABANDONED_STATES
    if is_failure or is_abandoned:
        reason_prefix = "abandoned" if is_abandoned else "failure"
        if age >= failure_ttl:
            return {"eligible": True, "reason": f"{reason_prefix}_ttl_expired"}
        if same_kind_rank >= failure_max_per_kind:
            return {"eligible": True, "reason": f"{reason_prefix}_retention_cap"}
        return {"eligible": False, "reason": f"{reason_prefix}_retained"}
    return {"eligible": False, "reason": "state_not_terminal"}


def _resolve_reparse_target(path: Path) -> Path:
    try:
        from tools.lx_symlink import LX_SYMLINK_TAG, read_target

        metadata = path.lstat()
        tag = getattr(metadata, "st_reparse_tag", 0)
        if tag == LX_SYMLINK_TAG:
            relative = read_target(path)
            target = path.parent / relative
            # Support only a fully plain, existing relative destination. Nested
            # reparse chains and unknown guest namespaces remain fail-closed.
            if not _chain_is_plain(target, boundary=path.parent):
                raise HousekeepingError(f"unsupported_lx_target_chain:{path}")
            return _absolute(target)
        if tag not in {0, 0xA000000C, 0xA0000003}:
            raise HousekeepingError(f"unsupported_reparse_tag:{path}:{tag:#x}")
        return _absolute(path.resolve(strict=True))
    except (OSError, RuntimeError, ValueError) as error:
        raise HousekeepingError(f"unresolved_reparse_target:{path}:{error}") from error


def _owned_dangling_link(path: Path, metadata: os.stat_result, lease: dict[str, Any] | None) -> dict[str, Any] | None:
    """Recognize a missing internal Windows link target without resolving it.

    Only known symlink/junction tags in a dead, terminal owned run qualify.
    Existing targets and other reparse chains retain the ordinary strict policy.
    """
    tag = getattr(metadata, "st_reparse_tag", 0)
    if os.name != "nt" or tag not in {0xA000000C, 0xA0000003} or lease is None:
        return None
    if lease.get("state") not in SUCCESS_STATES | FAILURE_STATES | {"retained-manual"}:
        return None
    if _lease_process_alive(lease):
        raise HousekeepingError(f"lease_process_alive:{path}:{lease.get('pid')}")
    raw = os.readlink(_windows_extended_path(path))
    target_path = _logical_path(raw)
    if raw.startswith("\\\\?\\") and (not target_path.is_absolute() or len(target_path.drive) != 2):
        return None
    if ".." in target_path.parts or (target_path.drive and not target_path.is_absolute()):
        return None
    target_parts = target_path.parts[1:] if target_path.anchor else target_path.parts
    if any(":" in part for part in target_parts):
        return None
    target = _absolute(path.parent / target_path)
    owned_root = _absolute(Path(str(lease["root"])))
    if not _is_within(target, owned_root):
        return None
    # Inspect lexical components with lstat only. Never follow a missing target,
    # another junction/symlink, or an unknown device/guest namespace.
    current = owned_root
    missing = False
    for part in target.relative_to(owned_root).parts:
        current /= part
        try:
            info = os.lstat(_windows_extended_path(current))
        except FileNotFoundError:
            missing = True
            break
        if _is_link_or_reparse(info) or not stat.S_ISDIR(info.st_mode):
            return None
    if not missing:
        return None
    after = os.lstat(_windows_extended_path(path))
    fields = ("st_dev", "st_ino", "st_mode", "st_size", "st_mtime_ns", "st_ctime_ns", "st_reparse_tag")
    if (
        any(getattr(metadata, field) != getattr(after, field) for field in fields)
        or os.readlink(_windows_extended_path(path)) != raw
    ):
        raise HousekeepingError(f"target_changed_during_snapshot:{path}")
    return {"target": str(target), "rawTarget": raw, "tag": tag, "dangling": True}


def _production_identity(lease: object) -> bool:
    if not isinstance(lease, dict):
        return False
    owner, kind = lease.get("owner"), lease.get("kind")
    return (isinstance(owner, str) and owner.startswith("docwen.release.")) or (
        isinstance(kind, str) and kind in _PRODUCTION_OWNERS
    )


def _nested_run_record(path: Path, *, recovery: bool = False, qa_text_fixture: bool = False) -> bool:
    """Distinguish a run at its declared location from copied fixture data."""
    metadata = os.lstat(_windows_extended_path(path))
    if _is_link_or_reparse(metadata) or not stat.S_ISREG(metadata.st_mode):
        return True
    with plain_reader(path, metadata) as stream:
        try:
            record = json.load(stream)
        except json.JSONDecodeError as error:
            # A managed recovery is written as a JSON object. Even an empty
            # file or a prefix of that object may be its only surviving trace.
            text = error.doc.strip()
            return not (qa_text_fixture and text and text.isprintable() and not text.startswith(("{", "[")))
        except (ValueError, RecursionError):
            return True
    if _production_identity(record):
        return True
    expected = path.parent
    if recovery:
        expected /= path.name.removesuffix(".recovery.json")
        if isinstance(record, dict) and "lease" in record:
            record = record["lease"]
        if (
            not isinstance(record, dict)
            or record.get("schemaVersion") != 1
            or not isinstance(record.get("owner"), str)
            or not record["owner"]
            or not isinstance(record.get("root"), str)
            or not Path(record["root"]).is_absolute()
        ):
            return True
        if _production_identity(record):
            return True
    return (
        isinstance(record, dict)
        and record.get("schemaVersion") == 1
        and isinstance(record.get("owner"), str)
        and record["owner"].startswith("docwen.")
        and isinstance(record.get("root"), str)
        and Path(record["root"]) == expected
    )


def _snapshot_tree(root: Path) -> dict[str, Any]:
    absolute_root = _absolute(root)
    root_metadata = os.lstat(_windows_extended_path(absolute_root))
    if not stat.S_ISDIR(root_metadata.st_mode) or _is_link_or_reparse(root_metadata):
        raise HousekeepingError(f"plain_directory_required:{absolute_root}")
    digest = hashlib.sha256()
    content_digest = hashlib.sha256()
    total_bytes = 0
    file_count = 0
    directory_count = 1
    latest_mtime_ns = root_metadata.st_mtime_ns
    reparse_points: list[dict[str, Any]] = []
    lease_marker_paths: list[Path] = []
    fixture_markers: list[Path] = []
    nested_recoveries: list[tuple[Path, dict[str, Any]]] = []
    owned_runs: dict[Path, dict[str, Any]] = {}

    def record(kind: str, relative: str, metadata: os.stat_result, extra: str = "") -> None:
        nonlocal latest_mtime_ns
        latest_mtime_ns = max(latest_mtime_ns, metadata.st_mtime_ns)
        digest.update(
            _canonical_json(
                {
                    "kind": kind,
                    "path": relative.replace(os.sep, "/"),
                    "device": metadata.st_dev,
                    "inode": metadata.st_ino,
                    "mode": stat.S_IFMT(metadata.st_mode),
                    # Windows may report different allocation sizes for an unchanged directory.
                    # Its entries and identity are checked separately; only file sizes are stable.
                    "size": 0 if kind in {"directory", "reparse-directory"} else metadata.st_size,
                    "mtimeNs": metadata.st_mtime_ns,
                    "ctimeNs": metadata.st_ctime_ns,
                    "extra": extra,
                }
            )
        )

    record("directory", ".", root_metadata)
    for current, directories, files in os.walk(
        _windows_extended_path(absolute_root),
        topdown=True,
        followlinks=False,
        onerror=_raise_walk_error,
    ):
        current_path = _logical_path(current)
        owned_run = next((owned_runs[parent] for parent in current_path.parents if parent in owned_runs), None)
        # A leased parent may contain both fixture data and independently owned runs.
        names = {os.path.normcase(name) for name in directories + files}
        if PRODUCTION_OUTPUT_LEASE in names or LEASE_NAME in names:
            if PRODUCTION_OUTPUT_LEASE in names and LEASE_NAME in names:
                raise HousekeepingError(f"conflicting_lease_markers:{current_path}")
            marker = current_path / (PRODUCTION_OUTPUT_LEASE if PRODUCTION_OUTPUT_LEASE in names else LEASE_NAME)
            if owned_run is not None and marker.name == LEASE_NAME and not _nested_run_record(marker):
                fixture_markers.append(marker)
            else:
                owned_run = _snapshot_lease(marker, root=absolute_root)
                if _production_identity(owned_run):
                    _assert_no_pending_run_recovery(current_path)
                owned_runs[current_path] = owned_run
                lease_marker_paths.append(marker)
        # The sibling run has not yet been visited in this top-down walk.
        for name in names:
            if name.endswith(".recovery.json"):
                if owned_run is None:
                    raise HousekeepingError(f"pending_run_recovery:{current_path / name}")
                nested_recoveries.append((current_path / name, owned_run))
        safe_directories: list[str] = []
        for name in sorted(directories):
            child = current_path / name
            metadata = os.lstat(_windows_extended_path(child))
            relative = str(child.relative_to(absolute_root))
            if _is_link_or_reparse(metadata):
                dangling = _owned_dangling_link(child, metadata, owned_run)
                target = Path(dangling["target"]) if dangling else _resolve_reparse_target(child)
                if not _is_within(target, absolute_root):
                    raise HousekeepingError(f"reparse_target_outside_target:{child}:{target}")
                reparse_points.append({"path": relative, "target": str(target), **(dangling or {})})
                extra = _canonical_json(dangling).decode("utf-8") if dangling else str(target)
                record("reparse-directory", relative, metadata, extra)
                continue
            if not stat.S_ISDIR(metadata.st_mode):
                raise HousekeepingError(f"unexpected_directory_entry:{child}")
            directory_count += 1
            safe_directories.append(name)
            record("directory", relative, metadata)
        directories[:] = safe_directories
        for name in sorted(files):
            child = current_path / name
            metadata = os.lstat(_windows_extended_path(child))
            relative = str(child.relative_to(absolute_root))
            if _is_link_or_reparse(metadata):
                dangling = _owned_dangling_link(child, metadata, owned_run)
                target = Path(dangling["target"]) if dangling else _resolve_reparse_target(child)
                if not _is_within(target, absolute_root):
                    raise HousekeepingError(f"reparse_target_outside_target:{child}:{target}")
                reparse_points.append({"path": relative, "target": str(target), **(dangling or {})})
                extra = _canonical_json(dangling).decode("utf-8") if dangling else str(target)
                record("reparse-file", relative, metadata, extra)
                continue
            if not stat.S_ISREG(metadata.st_mode):
                raise HousekeepingError(f"unsupported_special_file:{child}")
            file_count += 1
            total_bytes += metadata.st_size
            if file_count % 2000 == 0:
                print(
                    f"[housekeeping] scanned {file_count} files / {total_bytes} bytes: {absolute_root}", file=sys.stderr
                )
            record("file", relative, metadata)
            content_digest.update(relative.replace(os.sep, "/").encode("utf-8"))
            content_digest.update(b"\0")
            with open(_windows_extended_path(child), "rb") as stream:
                while chunk := stream.read(1024 * 1024):
                    content_digest.update(chunk)
            content_digest.update(b"\0")
            after_read = os.lstat(_windows_extended_path(child))
            if (
                after_read.st_dev,
                after_read.st_ino,
                after_read.st_mode,
                after_read.st_size,
                after_read.st_mtime_ns,
                after_read.st_ctime_ns,
            ) != (
                metadata.st_dev,
                metadata.st_ino,
                metadata.st_mode,
                metadata.st_size,
                metadata.st_mtime_ns,
                metadata.st_ctime_ns,
            ):
                raise HousekeepingError(f"target_changed_during_snapshot:{child}")

    after_root = os.lstat(_windows_extended_path(absolute_root))
    if (
        after_root.st_dev,
        after_root.st_ino,
        after_root.st_mode,
        after_root.st_mtime_ns,
        after_root.st_ctime_ns,
    ) != (
        root_metadata.st_dev,
        root_metadata.st_ino,
        root_metadata.st_mode,
        root_metadata.st_mtime_ns,
        root_metadata.st_ctime_ns,
    ):
        raise HousekeepingError(f"target_changed_during_snapshot:{absolute_root}")

    leases = [_snapshot_lease(marker, root=absolute_root) for marker in sorted(lease_marker_paths, key=str)]
    if any(lease != owned_runs[absolute_root / Path(lease["path"]).parent] for lease in leases) or any(
        _nested_run_record(marker) for marker in fixture_markers
    ):
        raise HousekeepingError(f"target_changed_during_snapshot:{absolute_root}")
    for recovery, parent in nested_recoveries:
        sibling = owned_runs.get(recovery.parent / recovery.name.removesuffix(".recovery.json"))
        # Nested pytest data can include plain text with a recovery suffix.
        # A missing sibling lease cannot establish that exception.
        qa_text_fixture = (
            sibling is not None
            and sibling is not parent
            and sibling["owner"] == parent["owner"] == "docwen.tools.qa"
            and sibling["kind"] == parent["kind"] == "pytest-runtime"
            and sibling["state"] == "retained-failure"
        )
        if _nested_run_record(recovery, recovery=True, qa_text_fixture=qa_text_fixture):
            raise HousekeepingError(f"pending_run_recovery:{recovery}")
    return {
        "bytes": total_bytes,
        "files": file_count,
        "directories": directory_count,
        "rootDevice": root_metadata.st_dev,
        "rootInode": root_metadata.st_ino,
        "rootMtimeNs": root_metadata.st_mtime_ns,
        "latestMtimeNs": latest_mtime_ns,
        "metadataSha256": digest.hexdigest(),
        "contentSha256": content_digest.hexdigest(),
        "reparsePoints": sorted(reparse_points, key=lambda item: item["path"]),
        "leases": leases,
    }


def _snapshot_lease(marker: Path, *, root: Path) -> dict[str, Any]:
    metadata = os.lstat(_windows_extended_path(marker))
    if _is_link_or_reparse(metadata) or not stat.S_ISREG(metadata.st_mode):
        raise HousekeepingError(f"unsafe_lease_marker:{marker}")
    with plain_reader(marker, metadata) as stream:
        payload_bytes = stream.read()
    payload = json.loads(payload_bytes.decode("utf-8"))
    if not isinstance(payload, dict) or payload.get("schemaVersion") != 1:
        raise HousekeepingError(f"invalid_lease_schema:{marker}")
    owner = payload.get("owner")
    if not isinstance(owner, str) or not owner.startswith("docwen."):
        raise HousekeepingError(f"foreign_lease_owner:{marker}")
    if not _valid_lease_pid(payload.get("pid")):
        raise HousekeepingError(f"invalid_lease_pid:{marker}")
    is_output = marker.name == PRODUCTION_OUTPUT_LEASE
    if is_output or _production_identity(payload):
        kind = payload.get("kind")
        allowed_states = ("active", "retained-cleanup-failure") if is_output else STATES
        if (
            not isinstance(kind, str)
            or _PRODUCTION_OWNERS.get(kind) != owner
            or (kind == PRODUCTION_OUTPUT_KIND) != is_output
            or metadata.st_nlink != 1
            or not isinstance(payload.get("state"), str)
            or payload["state"] not in allowed_states
        ):
            role = "output" if is_output else "work"
            raise HousekeepingError(f"invalid_production_{role}_lease:{marker}")
        _created_at(payload)
    lease_root = marker.parent.resolve(strict=True)
    if payload.get("root") != str(lease_root):
        raise HousekeepingError(f"lease_root_mismatch:{marker}")
    if not _is_within(lease_root, root):
        raise HousekeepingError(f"lease_outside_target:{marker}")
    return {
        "path": str(marker.relative_to(root)).replace(os.sep, "/"),
        "sha256": _sha256_bytes(payload_bytes),
        "markerDevice": metadata.st_dev,
        "markerInode": metadata.st_ino,
        "owner": owner,
        "kind": payload.get("kind"),
        "pid": payload.get("pid"),
        **({"processIdentity": payload["processIdentity"]} if "processIdentity" in payload else {}),
        "createdAt": payload.get("createdAt"),
        "state": payload.get("state"),
        "root": payload.get("root"),
        "shortDrive": payload.get("shortDrive"),
    }


def _managed_roots(workspace: Path) -> tuple[Path, ...]:
    return tuple(workspace / name for name in MANAGED_ROOT_NAMES) + tuple(
        repository / "build" for repository in registered_repositories(workspace) if (repository / ".git").exists()
    )


def _protected_roots(workspace: Path) -> tuple[Path, ...]:
    return tuple(workspace / name for name in PROTECTED_WORKSPACE_ROOT_NAMES)


def _openclaw_failure_boundary(target: Path, *, workspace: Path) -> Path | None:
    """Recognize an exact failed Gateway run, never its acceptance container."""
    acceptance = workspace / "acceptance"
    if acceptance not in target.parents:
        return None
    relative = target.relative_to(acceptance).parts
    if (
        len(relative) != 3
        or relative[1] != "build"
        or not re.fullmatch(r"openclaw-\d+\.\d+\.\d+-\d{8}", relative[0])
        or not re.fullmatch(r"oc-release-[A-Za-z0-9]+", relative[2])
    ):
        return None
    if workspace.parent / "repos" / "docwen-openclaw" not in registered_repositories(workspace):
        return None
    _validate_target_chain(target, boundary=workspace)
    marker = target / LEASE_NAME
    metadata = marker.lstat()
    if not stat.S_ISREG(metadata.st_mode) or _is_link_or_reparse(metadata):
        raise HousekeepingError(f"openclaw_failure_plain_lease_required:{target}")
    lease = _read_lease(marker, temp_root=acceptance).payload
    if (
        lease.get("owner") != "docwen.openclaw.release"
        or lease.get("kind") != "openclaw-release-work"
        or lease.get("state") not in {"retained-failure", "retained-cleanup-failure"}
    ):
        raise HousekeepingError(f"openclaw_failure_lease_required:{target}")
    if os.name == "nt" and not re.fullmatch(r"windows-filetime:[0-9a-f]{16}", str(lease.get("processIdentity"))):
        raise HousekeepingError(f"openclaw_failure_process_identity_required:{target}")
    _created_at(lease)
    return target.parent


def _classify_target(
    target: Path,
    *,
    workspace: Path,
    clean_dependencies: bool,
) -> tuple[str, Path]:
    absolute_target = _absolute(target)
    engineering_root = workspace.parent
    if clean_dependencies and absolute_target.name not in DEPENDENCY_DIRECTORY_NAMES:
        raise HousekeepingError(f"clean_deps_name_required:{absolute_target}")
    if not _is_within(absolute_target, engineering_root):
        raise HousekeepingError(f"target_outside_engineering_root:{absolute_target}")
    if not clean_dependencies:
        boundary = _openclaw_failure_boundary(absolute_target, workspace=workspace)
        if boundary is not None:
            return "openclaw-failure", boundary
    for protected in _protected_roots(workspace):
        if _is_within(absolute_target, protected):
            raise HousekeepingError(f"protected_target:{absolute_target}")
    repository_root = engineering_root / "repos"
    for managed in _managed_roots(workspace):
        if managed.parent in registered_repositories(workspace) and _is_within(absolute_target, managed):
            if not _chain_is_plain(managed, boundary=engineering_root):
                raise HousekeepingError(f"unsafe_managed_root:{managed}")
            if absolute_target == managed:
                raise HousekeepingError(f"managed_root_forbidden:{absolute_target}")
            if not (absolute_target / LEASE_NAME).is_file():
                raise HousekeepingError(f"repository_build_lease_required:{absolute_target}")
            tracked = subprocess.run(
                ["git", "-C", str(managed.parent), "ls-files", "--", str(absolute_target.relative_to(managed.parent))],
                check=True,
                capture_output=True,
                text=True,
            ).stdout
            if tracked.strip():
                raise HousekeepingError(f"tracked_build_content:{absolute_target}")
            return "explicit", managed
    if _is_within(absolute_target, repository_root):
        if not clean_dependencies or absolute_target.name not in DEPENDENCY_DIRECTORY_NAMES:
            raise HousekeepingError(f"repository_target_requires_clean_deps:{absolute_target}")
        repository = next((parent for parent in absolute_target.parents if parent.parent == repository_root), None)
        if repository is None or repository not in registered_repositories(workspace):
            raise HousekeepingError(f"unregistered_repository_dependency:{absolute_target}")
        try:
            git_metadata = (repository / ".git").lstat()
        except FileNotFoundError as error:
            raise HousekeepingError(f"repository_checkout_required:{repository}") from error
        if _is_link_or_reparse(git_metadata) or not (
            stat.S_ISDIR(git_metadata.st_mode) or stat.S_ISREG(git_metadata.st_mode)
        ):
            raise HousekeepingError(f"repository_checkout_required:{repository}")
        return "clean-deps", repository
    for managed_root in _managed_roots(workspace):
        if _is_within(absolute_target, managed_root):
            if absolute_target == managed_root:
                raise HousekeepingError(f"managed_root_forbidden:{absolute_target}")
            if absolute_target.name in DEPENDENCY_DIRECTORY_NAMES:
                if not clean_dependencies:
                    raise HousekeepingError(f"dependency_target_requires_clean_deps:{absolute_target}")
                return "clean-deps", managed_root
            return "explicit", managed_root
    if absolute_target.parent == engineering_root and absolute_target.name.casefold().startswith("temp-"):
        return "explicit-bypass", engineering_root
    raise HousekeepingError(f"target_not_in_allowed_root:{absolute_target}")


def _validate_target_chain(target: Path, *, boundary: Path) -> None:
    if not target.exists():
        raise HousekeepingError(f"target_missing:{target}")
    if not _chain_is_plain(target, boundary=boundary):
        raise HousekeepingError(f"target_chain_linked_or_reparse:{target}")
    # A child-only snapshot cannot bind an ancestor's marker or recovery hold.
    for parent in target.parents:
        if parent != boundary:
            _assert_no_pending_run_recovery(parent)
        marker = parent / PRODUCTION_OUTPUT_LEASE
        try:
            marker.lstat()
        except FileNotFoundError:
            pass
        else:
            raise HousekeepingError(f"production_output_subtree:{target}:{marker}")
        work_marker = parent / LEASE_NAME
        try:
            work_marker.lstat()
        except FileNotFoundError:
            pass
        else:
            try:
                lease = _snapshot_lease(work_marker, root=parent)
            except (OSError, ValueError, RecursionError) as error:
                raise HousekeepingError(f"invalid_ancestor_lease:{work_marker}:{error}") from error
            if _production_identity(lease):
                raise HousekeepingError(f"production_work_subtree:{target}:{work_marker}")
            if _lease_process_alive(lease):
                raise HousekeepingError(f"lease_process_alive:{parent}:{lease['pid']}")
            if _manual_hold(lease):
                raise HousekeepingError(f"manual_retention_held:{parent}")
        if parent == boundary:
            break


def _assert_no_pending_run_recovery(root: Path) -> None:
    recovery = root.parent / f"{root.name}.recovery.json"
    try:
        recovery.lstat()
    except FileNotFoundError:
        return
    except OSError as error:
        raise HousekeepingError(f"unreadable_run_recovery:{recovery}:{error}") from error
    # Presence is a hold, regardless of contents, identity or claimed success.
    # Never follow a link or infer cleanup authority from a recovery record.
    raise HousekeepingError(f"pending_run_recovery:{recovery}")


def _manual_hold(lease: dict[str, Any]) -> bool:
    return str(lease.get("state")).strip().casefold() == "retained-manual"


def _check_plan_leases(
    target: Path, identity: dict[str, Any], *, source: str, discovery: _LeaseRead | None = None
) -> None:
    leases = identity["leases"]
    if source == "lease-policy":
        roots = [lease for lease in leases if lease["path"] == LEASE_NAME]
        if len(roots) != 1:
            raise HousekeepingError(f"automatic_root_lease_missing:{target}")
        if discovery is not None:
            discovery.verify(identity, roots[0])
        # Even a self-consistent saved snapshot cannot authorize automatic
        # removal of an intentional hold. Recheck the live marker after scanning.
        _read_lease(target / LEASE_NAME, temp_root=target).verify(identity, roots[0])
    for lease in leases:
        if "/" in lease["path"] and _snapshot_lease(target / lease["path"], root=target) != lease:
            raise HousekeepingError(f"nested_lease_changed:{target}:{lease['path']}")
        if _lease_process_alive(lease):
            raise HousekeepingError(f"lease_process_alive:{target}:{lease.get('pid')}")
    for lease in leases:
        if (source == "lease-policy" or lease["path"] != LEASE_NAME) and _manual_hold(lease):
            raise HousekeepingError(f"manual_retention_held:{target}")
        if source == "lease-policy" and lease["kind"] in _REVIEW_OUTPUTS:
            raise HousekeepingError(f"production_output_requires_review:{target}")
        if lease["kind"] == "macos-candidate" and (source != "explicit" or lease["path"] != LEASE_NAME):
            raise HousekeepingError(f"production_candidate_requires_exact_target:{target}")
        if source == "lease-policy" and _production_identity(lease) and lease["path"] != LEASE_NAME:
            raise HousekeepingError(f"nested_production_work_requires_review:{target}")


def _entry_for_target(
    target: Path,
    *,
    workspace: Path,
    reason: str,
    discovery: _LeaseRead | None = None,
    clean_dependencies: bool = False,
) -> dict[str, Any]:
    normalized_reason = reason.strip()
    if not normalized_reason:
        raise HousekeepingError("target_reason_required")
    classified_source, boundary = _classify_target(
        target,
        workspace=workspace,
        clean_dependencies=clean_dependencies,
    )
    source = "lease-policy" if discovery is not None else classified_source
    absolute_target = _absolute(target)
    _validate_target_chain(absolute_target, boundary=boundary)
    _assert_no_pending_run_recovery(absolute_target)
    print(f"[housekeeping] scan: {absolute_target}", file=sys.stderr)
    identity = _snapshot_tree(absolute_target)
    _check_plan_leases(absolute_target, identity, source=source, discovery=discovery)
    # An ancestor can acquire a lease during a long content scan without
    # changing a single byte or timestamp in the selected subtree.
    _validate_target_chain(absolute_target, boundary=boundary)
    return {
        "path": str(absolute_target),
        "source": source,
        "reason": normalized_reason,
        "allowedBoundary": str(_absolute(boundary)),
        "identity": identity,
    }


def _assert_non_overlapping(entries: Sequence[dict[str, Any]]) -> None:
    paths = sorted((_absolute(Path(str(entry["path"]))) for entry in entries), key=lambda path: len(path.parts))
    for index, path in enumerate(paths):
        for parent in paths[:index]:
            if _is_within(path, parent):
                raise HousekeepingError(f"overlapping_targets:{parent}:{path}")


def _bypass_observations(workspace: Path) -> list[dict[str, Any]]:
    engineering_root = workspace.parent
    observations: list[dict[str, Any]] = []
    for path in sorted(engineering_root.glob("temp-*"), key=lambda item: os.path.normcase(str(item))):
        try:
            metadata = path.lstat()
            observations.append(
                {
                    "path": str(_absolute(path)),
                    "isDirectory": stat.S_ISDIR(metadata.st_mode),
                    "isReparse": _is_link_or_reparse(metadata),
                    "rootMtimeNs": metadata.st_mtime_ns,
                    "reportedOnly": True,
                }
            )
        except OSError as error:
            observations.append({"path": str(_absolute(path)), "error": str(error), "reportedOnly": True})
    return observations


def _pending_apply_targets(workspace: Path) -> Iterator[tuple[Path, Path]]:
    """Search the same plain diagnostics subtree accepted by save_plan and apply_saved_plan."""
    root = _diagnostics_root(workspace)
    try:
        root.lstat()
    except FileNotFoundError:
        return
    directories = [root]
    while directories:
        directory = directories.pop()
        if not _chain_is_plain(directory, boundary=workspace):
            raise HousekeepingError(f"unsafe_progress_directory:{directory}")
        with os.scandir(directory) as entries:
            for item in entries:
                metadata = item.stat(follow_symlinks=False)
                path = Path(item.path)
                if _is_link_or_reparse(metadata):
                    raise HousekeepingError(f"linked_diagnostics_entry:{path}")
                if stat.S_ISDIR(metadata.st_mode):
                    directories.append(path)
                    continue
                if not os.path.normcase(item.name).endswith((".progress.json", ".progress.json.tmp")):
                    continue
                _validate_plan_path(path, workspace=workspace, must_exist=True)
                # Windows DirEntry.stat omits the file ID and link count.
                metadata = path.lstat()
                if metadata.st_nlink != 1:
                    raise HousekeepingError(f"linked_apply_progress:{path}")
                with plain_reader(path, metadata) as stream:
                    journal = json.load(stream)
                if not isinstance(journal, dict):
                    raise HousekeepingError(f"invalid_apply_progress:{path}")
                if journal.get("schema") != "docwen.housekeeping-progress.v1":
                    continue
                if "pending" not in journal:
                    raise HousekeepingError(f"invalid_apply_progress:{path}")
                pending = journal["pending"]
                if pending is None:
                    continue
                target = pending.get("path") if isinstance(pending, dict) else None
                if not isinstance(target, str) or not Path(target).is_absolute():
                    raise HousekeepingError(f"invalid_pending_target:{path}")
                yield path, _absolute(Path(target))


def _overlaps_pending(target: Path, pending: Path) -> bool:
    # Compare path components without resolving (possibly absent) recovery evidence.
    return target.is_relative_to(pending) or pending.is_relative_to(target)


def _assert_no_pending_apply(
    workspace: Path, targets: Sequence[Path], *, reason: str = "previous_apply_outcome_unconfirmed_review_journal"
) -> None:
    if not targets:
        return
    candidates = tuple(_absolute(target) for target in targets)
    for progress, pending in _pending_apply_targets(workspace):
        if any(_overlaps_pending(target, pending) for target in candidates):
            raise HousekeepingError(f"{reason}:{progress}")


def _automatic_lease_candidates(
    *,
    workspace: Path,
    current_time: datetime,
    failure_ttl: timedelta,
    failure_max_per_kind: int,
) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    discovered: list[_LeaseRead] = []
    skipped: list[dict[str, str]] = []
    try:
        pending_targets = {target for _, target in _pending_apply_targets(workspace)}
    except (OSError, ValueError, KeyError, TypeError) as error:
        # A prior refusal cannot be ruled out when the inventory is incomplete.
        return [], [{"path": str(_diagnostics_root(workspace)), "reason": f"unreadable_apply_progress:{error}"}]
    for managed_root in _managed_roots(workspace):
        if not managed_root.exists():
            continue
        if not managed_root.is_dir() or not _chain_is_plain(managed_root, boundary=workspace.parent):
            raise HousekeepingError(f"unsafe_managed_root:{managed_root}")
        scan_errors: list[dict[str, str]] = []
        markers = _lease_markers(managed_root, errors=scan_errors)
        skipped.extend(scan_errors)
        for marker in markers:
            try:
                candidate = _read_lease(marker, temp_root=managed_root)
                _created_at(candidate.payload)
                discovered.append(candidate)
            except (OSError, ValueError, json.JSONDecodeError) as error:
                skipped.append({"path": str(marker.parent), "reason": str(error)})

    failure_groups: dict[str, list[_LeaseRead]] = {}
    for candidate in discovered:
        state = str(candidate.payload.get("state") or "").strip().casefold()
        if state in FAILURE_STATES or state in ABANDONED_STATES:
            kind = str(candidate.payload.get("kind") or candidate.payload.get("owner") or "unknown")
            failure_groups.setdefault(kind, []).append(candidate)
    failure_rank: dict[str, int] = {}
    for candidates in failure_groups.values():
        candidates.sort(key=lambda item: _created_at(item.payload), reverse=True)
        for rank, candidate in enumerate(candidates):
            failure_rank[os.path.normcase(str(candidate.root))] = rank

    entries: list[dict[str, Any]] = []
    for candidate in discovered:
        leased_root, payload = candidate.root, candidate.payload
        if any(_overlaps_pending(leased_root, pending) for pending in pending_targets):
            skipped.append({"path": str(leased_root), "reason": "previous_apply_outcome_unconfirmed"})
            continue
        if _lease_process_alive(payload):
            skipped.append({"path": str(leased_root), "reason": "owner_process_alive"})
            continue
        if payload.get("kind") in _REVIEW_OUTPUTS:
            skipped.append({"path": str(leased_root), "reason": "production_output_requires_review"})
            continue
        if payload.get("state") == "retained-manual":
            skipped.append(
                {"path": str(leased_root), "reason": manual_retention_observation(payload, now=current_time)}
            )
            continue
        if leased_root.name in DEPENDENCY_DIRECTORY_NAMES:
            skipped.append({"path": str(leased_root), "reason": "dependency_target_requires_clean_deps"})
            continue
        age = current_time - _created_at(payload)
        decision = retention_decision(
            state=payload.get("state"),
            age=age,
            same_kind_rank=failure_rank.get(os.path.normcase(str(leased_root)), 0),
            failure_ttl=failure_ttl,
            failure_max_per_kind=failure_max_per_kind,
        )
        if not decision["eligible"]:
            skipped.append({"path": str(leased_root), "reason": str(decision["reason"])})
            continue
        try:
            entry = _entry_for_target(
                leased_root,
                workspace=workspace,
                reason=str(decision["reason"]),
                discovery=candidate,
            )
        except (OSError, ValueError) as error:
            # An automatic sweep must preserve rejected roots and report the
            # refusal, rather than retrying it through another deletion path
            # or preventing unrelated, safely owned QA runs from starting.
            skipped.append({"path": str(leased_root), "reason": str(error)})
            continue
        entry["allowedBoundary"] = str(_absolute(candidate.boundary))
        entries.append(entry)
    return entries, skipped


def _plan_without_fingerprint(plan: dict[str, Any]) -> dict[str, Any]:
    return {key: value for key, value in plan.items() if key != "planFingerprint"}


def _bind_recycle_payload(identity: dict[str, Any], root: Path) -> None:
    proof = snapshot_payload(root)
    for field in ("rootDevice", "rootInode", "bytes", "files", "directories", "contentSha256"):
        if proof[field] != identity[field]:
            raise HousekeepingError(f"recycle_source_changed_during_binding:{root}:{field}")
    if len(proof["reparsePoints"]) != len(identity["reparsePoints"]):
        raise HousekeepingError(f"recycle_source_links_changed_during_binding:{root}")
    identity["recyclePayload"] = proof


def _plan_fingerprint(plan: dict[str, Any]) -> str:
    return _sha256_bytes(_canonical_json(_plan_without_fingerprint(plan)))


def _execution_environment() -> dict[str, Any]:
    """Bind plans to the existing interpreter and cleanup implementation."""
    executable = Path(sys.executable).resolve(strict=True)
    tool_root = Path(__file__).resolve().parent
    sources = (
        "workspace_cleanup.py",
        "housekeeping_journal.py",
        "process_identity.py",
        "recycle.py",
        "recycle_payload.py",
        "run_lease.py",
        "windows_short_path.py",
        "workspace_root.py",
    )
    return {
        "schema": "docwen.housekeeping-environment.v1",
        "interpreter": str(executable),
        "interpreterSha256": _sha256_bytes(executable.read_bytes()),
        "prefix": str(Path(sys.prefix).resolve(strict=True)),
        "basePrefix": str(Path(sys.base_prefix).resolve(strict=True)),
        "pythonVersion": sys.version,
        "platform": sys.platform,
        "toolRoot": str(tool_root),
        "toolSha256": {name: _sha256_bytes((tool_root / name).read_bytes()) for name in sources},
    }


def create_plan(
    *,
    workspace_root: Path,
    explicit_targets: Sequence[Path] = (),
    reason: str | None = None,
    clean_dependency_targets: Sequence[Path] = (),
    now: datetime | None = None,
    failure_ttl: timedelta = DEFAULT_FAILURE_TTL,
    failure_max_per_kind: int = DEFAULT_FAILURE_MAX_PER_KIND,
    disposition: str | None = None,
) -> dict[str, Any]:
    disposition = disposition or ("recycle" if os.name == "nt" else "delete")
    if disposition not in {"delete", "recycle"}:
        raise HousekeepingError("unsupported_disposition")
    workspace = _absolute(workspace_root)
    if not workspace.is_dir() or not _chain_is_plain(workspace, boundary=workspace):
        raise HousekeepingError(f"unsafe_workspace_root:{workspace}")
    current_time = (now or datetime.now(UTC)).astimezone(UTC)
    entries: list[dict[str, Any]] = []
    skipped: list[dict[str, str]] = []
    if explicit_targets or clean_dependency_targets:
        if explicit_targets and (reason is None or not reason.strip()):
            raise HousekeepingError("explicit_target_reason_required")
        _assert_no_pending_apply(workspace, (*explicit_targets, *clean_dependency_targets))
        entries.extend(
            _entry_for_target(target, workspace=workspace, reason=str(reason), clean_dependencies=False)
            for target in explicit_targets
        )
        entries.extend(
            _entry_for_target(
                target,
                workspace=workspace,
                reason="explicit_clean_deps",
                clean_dependencies=True,
            )
            for target in clean_dependency_targets
        )
    else:
        automatic_entries, skipped = _automatic_lease_candidates(
            workspace=workspace,
            current_time=current_time,
            failure_ttl=failure_ttl,
            failure_max_per_kind=failure_max_per_kind,
        )
        entries.extend(automatic_entries)
    entries.sort(key=lambda entry: os.path.normcase(str(entry["path"])))
    _assert_non_overlapping(entries)
    if os.name == "nt" and disposition != "recycle" and any(entry["source"] == "openclaw-failure" for entry in entries):
        raise HousekeepingError("openclaw_failure_requires_recycle")
    if disposition == "recycle":
        for entry in entries:
            _bind_recycle_payload(entry["identity"], Path(entry["path"]))
    plan: dict[str, Any] = {
        "disposition": disposition,
        "schema": PLAN_SCHEMA,
        "executionEnvironment": _execution_environment(),
        "createdAt": current_time.isoformat().replace("+00:00", "Z"),
        "workspaceRoot": str(workspace),
        "engineeringRoot": str(workspace.parent),
        "policy": {
            "managedRoots": [str(path) for path in _managed_roots(workspace)],
            "protectedRoots": [str(path) for path in _protected_roots(workspace)] + [str(workspace.parent / "repos")],
            "failureTtlSeconds": int(failure_ttl.total_seconds()),
            "failureMaxPerKind": failure_max_per_kind,
            "dependencyDirectories": sorted(DEPENDENCY_DIRECTORY_NAMES),
        },
        "entries": entries,
        "observations": {
            "rootTempBypasses": _bypass_observations(workspace),
            "skipped": [
                {**item, "action": observation_action(item["reason"])}
                for item in sorted(skipped, key=lambda item: os.path.normcase(item["path"]))
            ],
        },
    }
    plan["planFingerprint"] = _plan_fingerprint(plan)
    return plan


def observation_action(reason: str) -> str:
    """Explain a refusal without weakening its boundary or mutating a lease."""
    if "production_output_requires_review" in reason:
        return "Preserve production output and publication records until the release owner verifies their disposition."
    if "run_recovery" in reason:
        return "Preserve the run and its sibling recovery record; reconcile them manually before retiring either."
    if "apply_progress" in reason or "apply_outcome" in reason:
        return "Inspect the saved progress and actual recovery entries; do not retry a refused or ambiguous mutation."
    if "manual_retention" in reason or reason == "state_not_terminal":
        return "Ask the recorded owner to review the hold and its reason/deadline; expiry does not authorize removal."
    if "root_mismatch" in reason:
        return "Compare the recorded root with the actual run identity; do not rewrite the lease to authorize deletion."
    if "reparse" in reason or "link" in reason:
        return (
            "Review the reported link and its referenced run together; preserve both until dependencies are resolved."
        )
    if "owner" in reason and "alive" in reason:
        return "Wait for the owner and its consumers to exit; recheck PID creation identity."
    if "Permission" in reason or "denied" in reason or "refused" in reason:
        return "Stop this target and record the refusal; do not change ACLs or use a different deletion route."
    if "abandoned" in reason:
        return "Owner is gone; retain the original active state as interrupted evidence, never infer success."
    return "Preserve the target and inspect its lease and recorded reason before creating a new plan."


def _diagnostics_root(workspace: Path) -> Path:
    return workspace / "diagnostics"


def _validate_plan_path(plan_path: Path, *, workspace: Path, must_exist: bool) -> Path:
    absolute_path = _absolute(plan_path)
    diagnostics = _diagnostics_root(workspace)
    if not _is_within(absolute_path, diagnostics) or absolute_path == diagnostics:
        raise HousekeepingError(f"plan_path_must_be_under_diagnostics:{absolute_path}")
    parent = absolute_path.parent
    if not parent.exists() or not _chain_is_plain(parent, boundary=diagnostics):
        raise HousekeepingError(f"unsafe_plan_parent:{parent}")
    if must_exist:
        metadata = absolute_path.lstat()
        if not stat.S_ISREG(metadata.st_mode) or _is_link_or_reparse(metadata):
            raise HousekeepingError(f"plain_plan_file_required:{absolute_path}")
    return absolute_path


def save_plan(plan: dict[str, Any], plan_path: Path) -> Path:
    workspace = _absolute(Path(str(plan.get("workspaceRoot", ""))))
    if plan.get("schema") != PLAN_SCHEMA or plan.get("planFingerprint") != _plan_fingerprint(plan):
        raise HousekeepingError("invalid_plan_before_save")
    destination = _validate_plan_path(plan_path, workspace=workspace, must_exist=False)
    try:
        with destination.open("x", encoding="utf-8", newline="\n") as stream:
            json.dump(plan, stream, ensure_ascii=False, indent=2, sort_keys=True)
            stream.write("\n")
    except FileExistsError as error:
        raise HousekeepingError(f"plan_path_exists:{destination}") from error
    return destination


def load_plan(plan_path: Path, *, workspace_root: Path | None = None) -> dict[str, Any]:
    candidate = _absolute(plan_path)
    if workspace_root is not None:
        _validate_plan_path(candidate, workspace=_absolute(workspace_root), must_exist=True)
    else:
        metadata = candidate.lstat()
        if not stat.S_ISREG(metadata.st_mode) or _is_link_or_reparse(metadata):
            raise HousekeepingError(f"plain_plan_file_required:{candidate}")
    payload = _read_json_object(candidate)
    if payload.get("schema") != PLAN_SCHEMA:
        raise HousekeepingError("unsupported_plan_schema")
    workspace = _absolute(Path(str(payload.get("workspaceRoot", ""))))
    if workspace_root is not None and workspace != _absolute(workspace_root):
        raise HousekeepingError(f"plan_workspace_mismatch:{workspace}")
    _validate_plan_path(candidate, workspace=workspace, must_exist=True)
    if payload.get("planFingerprint") != _plan_fingerprint(payload):
        raise HousekeepingError("plan_fingerprint_mismatch")
    return payload


def _revalidate_entry(entry: dict[str, Any], *, workspace: Path) -> dict[str, Any]:
    path = _absolute(Path(str(entry.get("path", ""))))
    source = str(entry.get("source", ""))
    clean_dependencies = source == "clean-deps"
    if source == "published-candidate":
        receipt = Path(str(entry.get("publicationReceipt", "")))
        boundary, receipt_sha256, receipt_identity = _published_candidate_boundary(
            path,
            workspace=workspace,
            receipt=receipt,
            artifact_id=entry.get("artifactId"),
            artifact_digest=entry.get("artifactDigest"),
        )
        if receipt_sha256 != entry.get("publicationReceiptSha256") or receipt_identity != entry.get(
            "publicationReceiptIdentity"
        ):
            raise HousekeepingError("publication_receipt_changed")
        classified_source = source
    else:
        classified_source, boundary = _classify_target(
            path,
            workspace=workspace,
            clean_dependencies=clean_dependencies,
        )
    source_matches = source == classified_source or (source == "lease-policy" and classified_source == "explicit")
    if not source_matches:
        raise HousekeepingError(f"plan_source_mismatch:{path}:{source}:{classified_source}")
    planned_boundary = _absolute(Path(str(entry.get("allowedBoundary", ""))))
    if planned_boundary != _absolute(boundary):
        raise HousekeepingError(f"allowed_boundary_mismatch:{path}")
    _validate_target_chain(path, boundary=boundary)
    _assert_no_pending_run_recovery(path)
    current_identity = _snapshot_tree(path)
    if "recyclePayload" in entry.get("identity", {}):
        _bind_recycle_payload(current_identity, path)
    if current_identity != entry.get("identity"):
        raise HousekeepingError(f"target_identity_changed:{path}")
    _check_plan_leases(path, current_identity, source=source)
    _validate_target_chain(path, boundary=boundary)
    return current_identity


def _unmount_entry_short_drives(entry: dict[str, Any]) -> None:
    path = _absolute(Path(str(entry["path"])))
    for lease in entry["identity"]["leases"]:
        short_drive = lease.get("shortDrive")
        if short_drive is None:
            continue
        if not isinstance(short_drive, str):
            raise HousekeepingError(f"invalid_short_drive:{path}")
        lease_root = path / Path(str(lease["path"])).parent
        try:
            unmount_short_drive(short_drive, expected_target=lease_root)
        except ShortPathDriveError as error:
            raise HousekeepingError(str(error)) from error


def _publication_owner() -> dict[str, str]:
    # Only an explicitly configured local adapter can speak for consumers.
    # Neither a plan nor an artifact may select the executable.
    script = Path(os.environ.get("DOCWEN_PUBLICATION_GUARD", ""))
    if (
        not script.is_absolute()
        or script.suffix != ".mjs"
        or not _chain_is_plain(script, boundary=Path(script.anchor))
        or not script.is_file()
        or script.stat().st_nlink != 1
    ):
        raise HousekeepingError("publication_consumer_owner_required")
    return {"path": str(script), "sha256": _sha256_bytes(script.read_bytes())}


def _publication_recovery(target: Path, receipt: Path) -> None:
    workspace = target.parent.parent
    if not is_governed_workspace_root(workspace):
        raise HousekeepingError("publication_workspace_unconfirmed")
    _assert_no_pending_run_recovery(target)
    for marker in (
        target.parent / LEASE_NAME,
        target.parent / ".docwen-temp-lease.next",
        workspace / LEASE_NAME,
        workspace / ".docwen-temp-lease.next",
        receipt.parent / LEASE_NAME,
        receipt.parent / ".docwen-temp-lease.next",
        target.with_name(target.name + ".lease.json"),
        receipt.with_suffix(".next"),
    ):
        try:
            marker.lstat()
        except FileNotFoundError:
            continue
        raise HousekeepingError(f"publication_candidate_still_owned:{marker}")
    # A previous interrupted apply may be under another plan name.
    _assert_no_pending_apply(workspace, (target,), reason="publication_recovery_pending")


def _publication_receipt(receipt: Path) -> tuple[bytes, dict[str, int]]:
    metadata = receipt.lstat()
    if not stat.S_ISREG(metadata.st_mode) or metadata.st_nlink != 1 or _is_link_or_reparse(metadata):
        raise HousekeepingError("publication_receipt_not_plain")
    with plain_reader(receipt, metadata) as stream:
        content = stream.read()
    return content, {"device": metadata.st_dev, "inode": metadata.st_ino, "mtimeNs": metadata.st_mtime_ns}


@contextmanager
def _publication_guard(entry: dict[str, Any]) -> Iterator[subprocess.Popen[bytes]]:
    """Keep the native catalog reservation alive through the plan write or disposition."""
    owner = _publication_owner()
    if owner != entry.get("publicationOwner"):
        raise HousekeepingError("publication_consumer_owner_changed")
    target, receipt = Path(entry["path"]), Path(entry["publicationReceipt"])
    request = _canonical_json(
        {
            key: entry[key]
            for key in (
                "path",
                "publicationReceipt",
                "publicationReceiptSha256",
                "artifactId",
                "artifactDigest",
                "publicationOwner",
            )
        }
    )
    with subprocess.Popen(
        ["node", owner["path"]],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    ) as guard:
        assert guard.stdin
        timer = threading.Timer(90, guard.kill)
        timer.start()
        try:
            guard.stdin.write(request + b"\n")
            guard.stdin.flush()
            assert guard.stdout
            response = guard.stdout.readline(128)
            timer.cancel()
            if response != b"held " + _sha256_bytes(request).encode("ascii") + b"\n" or guard.poll() is not None:
                raise HousekeepingError("publication_consumer_active_or_unconfirmed")
            _publication_recovery(target, receipt)
            raw, identity = _publication_receipt(receipt)
            if (
                identity != entry["publicationReceiptIdentity"]
                or _sha256_bytes(raw) != entry["publicationReceiptSha256"]
                or guard.poll() is not None
            ):
                raise HousekeepingError("publication_binding_changed")
            yield guard
        finally:
            timer.cancel()
            guard.stdin.close()
            try:
                guard.wait(timeout=15)
            except subprocess.TimeoutExpired as error:
                guard.kill()
                raise HousekeepingError("publication_guard_release_unconfirmed") from error
        if guard.returncode:
            raise HousekeepingError("publication_guard_release_unconfirmed")


def _verify_public_readback(state: dict[str, Any], producer: dict[str, Any]) -> None:
    """Distinguish the anonymous v3 byte readback from a publish checkpoint."""
    creation = state.get("draftCreationId")
    basis = state.get("creationBasis")
    if (
        state.get("downloadAccess") != "anonymous"
        or not isinstance(creation, str)
        or not re.fullmatch("[0-9a-f]{32}", creation)
        or basis not in ("created", "observed")
    ):
        raise HousekeepingError("publication_readback_incomplete")
    if state["artifactId"] == producer["artifactId"] or state["artifactDigest"] == producer["artifactDigest"]:
        raise HousekeepingError("publication_artifact_identity_conflict")
    # A standalone verify observes the public release without acceptance
    # arguments. A bound recheck of an existing release can also be observed.
    if basis == "observed" and "acceptanceArtifactId" not in state and "acceptanceArtifactDigest" not in state:
        return
    acceptance = state.get("acceptanceArtifactId")
    digest = state.get("acceptanceArtifactDigest")
    if (
        type(acceptance) is not int
        or acceptance <= 0
        or acceptance in (state["artifactId"], producer["artifactId"])
        or not isinstance(digest, str)
        or not re.fullmatch("sha256:[0-9a-f]{64}", digest)
        or digest in (state["artifactDigest"], producer["artifactDigest"])
    ):
        raise HousekeepingError("publication_acceptance_identity_invalid")


def _published_candidate_boundary(
    target: Path, *, workspace: Path, receipt: Path, artifact_id: object, artifact_digest: object
) -> tuple[Path, str, dict[str, int]]:
    boundary = workspace / "artifacts"
    if target.parent != boundary or receipt.parent != workspace / "acceptance":
        raise HousekeepingError("publication_closeout_boundary_mismatch")
    _validate_target_chain(target, boundary=workspace)
    if not _chain_is_plain(receipt, boundary=workspace):
        raise HousekeepingError("publication_receipt_not_plain")
    from scripts.release.publication_contract import (
        MANIFEST_NAME,
        SCHEMA,
        SOURCE_ROOT,
        PublicationError,
        file_identity,
        parse_object,
        publication_assets,
        verify_inventory,
    )

    _publication_recovery(target, receipt)
    receipt_bytes, receipt_identity = _publication_receipt(receipt)
    state = parse_object(receipt_bytes)
    if state.get("schema") != "docwen-publication-progress-v1" or state.get("stage") != "verified":
        raise HousekeepingError("publication_not_verified")
    release_id = state.get("releaseId")
    if (
        "pending" not in state
        or state["pending"] is not None
        or type(artifact_id) is not int
        or artifact_id <= 0
        or not isinstance(artifact_digest, str)
        or not re.fullmatch("sha256:[0-9a-f]{64}", artifact_digest)
        or type(state.get("artifactId")) is not int
        or state["artifactId"] != artifact_id
        or state.get("artifactDigest") != artifact_digest
        or type(release_id) is not int
        or release_id <= 0
        or state.get("provenance") != "verified"
    ):
        raise HousekeepingError("publication_identity_incomplete")
    assets = state.get("assets")
    if not isinstance(assets, dict) or MANIFEST_NAME in assets or not state.get("version"):
        raise HousekeepingError("publication_inventory_incomplete")
    files = list(target.iterdir())
    if {p.name for p in files} != set(assets) | {MANIFEST_NAME}:
        raise HousekeepingError("publication_inventory_incomplete")
    for file in files:
        if not _chain_is_plain(file, boundary=target) or not file.is_file() or file.stat().st_nlink != 1:
            raise HousekeepingError("publication_asset_not_plain")
    # Authenticate the original manifest before choosing its inventory contract.
    if file_identity(target / MANIFEST_NAME)["sha256"] != state.get("manifestSha256"):
        raise HousekeepingError("publication_asset_changed")
    try:
        manifest = verify_inventory(
            target,
            repository=state["repository"],
            version=state["version"],
            commit=state["sourceCommit"],
            source=SOURCE_ROOT,
        )
    except (PublicationError, KeyError, TypeError, ValueError) as exc:
        raise HousekeepingError("publication_asset_changed") from exc
    if manifest["schema"] == SCHEMA:
        _verify_public_readback(state, manifest["client"]["producer"])
    ids: set[int] = set()
    for name, identity in publication_assets(target, manifest).items():
        record = assets[name]
        asset_id = record.get("id") if isinstance(record, dict) else None
        if type(asset_id) is not int or asset_id <= 0 or asset_id in ids:
            raise HousekeepingError("publication_identity_incomplete")
        ids.add(asset_id)
        if record != {"id": asset_id, **identity} or type(record["bytes"]) is not int:
            raise HousekeepingError("publication_asset_changed")
    return boundary, _sha256_bytes(receipt_bytes), receipt_identity


def plan_published_candidate(
    directory: Path, receipt: Path, *, expected_artifact_id: int, expected_artifact_digest: str
) -> Path | None:
    """Plan retirement only for a verified local publication; never delete on publish."""
    target, receipt = _absolute(directory), _absolute(receipt)
    workspace = target.parent.parent
    # Hosted CI artifacts are owned by the runner, not this workspace lifecycle.
    if target.parent.name != "artifacts" or not is_governed_workspace_root(workspace):
        return None
    boundary, receipt_sha256, receipt_identity = _published_candidate_boundary(
        target,
        workspace=workspace,
        receipt=receipt,
        artifact_id=expected_artifact_id,
        artifact_digest=expected_artifact_digest,
    )
    print(f"[housekeeping] scan: {target}", file=sys.stderr)
    identity = _snapshot_tree(target)
    if os.name == "nt":
        _bind_recycle_payload(identity, target)
    plan = {
        "schema": PLAN_SCHEMA,
        "executionEnvironment": _execution_environment(),
        "workspaceRoot": str(workspace),
        "createdAt": datetime.now(UTC).isoformat(),
        "disposition": "recycle" if os.name == "nt" else "delete",
        "entries": [
            {
                "path": str(target),
                "source": "published-candidate",
                "allowedBoundary": str(boundary),
                "reason": "immutable_publication_verified",
                "identity": identity,
                "publicationReceipt": str(receipt),
                "artifactId": expected_artifact_id,
                "artifactDigest": expected_artifact_digest,
                "publicationOwner": _publication_owner(),
                "publicationReceiptSha256": receipt_sha256,
                "publicationReceiptIdentity": receipt_identity,
            }
        ],
    }
    plan["planFingerprint"] = _plan_fingerprint(plan)
    stamp = datetime.now(UTC).strftime("%Y%m%dT%H%M%S%fZ")
    with _publication_guard(plan["entries"][0]):
        return save_plan(plan, workspace / "diagnostics" / f"publication-closeout-{stamp}.json")


def apply_saved_plan(plan_path: Path, *, workspace_root: Path) -> dict[str, Any]:
    """Apply one saved plan after a full preflight and per-target revalidation."""

    plan = load_plan(plan_path, workspace_root=workspace_root)
    if "executionEnvironment" not in plan:
        raise HousekeepingError("plan_execution_environment_missing_regenerate_plan")
    if plan["executionEnvironment"] != _execution_environment():
        raise HousekeepingError("plan_execution_environment_changed_use_original_environment_or_regenerate_plan")
    workspace = _absolute(Path(str(plan["workspaceRoot"])))
    progress = _absolute(plan_path).with_suffix(".progress.json")
    lock = workspace / "diagnostics" / "housekeeping-apply.lock"
    for path in (progress, lock):
        _validate_plan_path(path, workspace=workspace, must_exist=path.exists() or path.is_symlink())
    with exclusive_apply(lock), ExitStack() as guards:
        journal = ApplyJournal(progress, str(plan["planFingerprint"]))
        return _apply_with_journal(plan, plan_path=plan_path, journal=journal, guards=guards)


def _apply_with_journal(
    plan: dict[str, Any], *, plan_path: Path, journal: ApplyJournal, guards: ExitStack
) -> dict[str, Any]:
    disposition = plan.get("disposition", "delete")
    if disposition not in {"delete", "recycle"}:
        raise HousekeepingError("unsupported_disposition")
    if disposition == "recycle" and os.name != "nt":
        raise HousekeepingError("recycle_requires_windows")
    workspace = _absolute(Path(str(plan["workspaceRoot"])))
    entries = plan.get("entries")
    if not isinstance(entries, list):
        raise HousekeepingError("plan_entries_must_be_list")
    if any(entry.get("source") == "published-candidate" for entry in entries) and (
        len(entries) != 1 or (os.name == "nt" and disposition != "recycle")
    ):
        raise HousekeepingError("publication_closeout_scope_mismatch")
    if (
        os.name == "nt"
        and disposition != "recycle"
        and any(entry.get("source") == "openclaw-failure" for entry in entries)
    ):
        raise HousekeepingError("openclaw_failure_requires_recycle")
    _assert_non_overlapping(entries)
    if disposition == "recycle":
        for entry in entries:
            try:
                require_payload_identity(entry.get("identity", {}).get("recyclePayload"))
            except ValueError as error:
                raise HousekeepingError(f"recycle_plan_missing_payload_proof_regenerate:{entry.get('path')}") from error
    completed = journal.payload["completed"]
    completed_paths = [item["path"] for item in completed]
    if completed_paths != [item["path"] for item in entries[: len(completed)]]:
        raise HousekeepingError("housekeeping_journal_entry_mismatch")
    for item, entry in zip(completed, entries, strict=False):
        path = Path(item["path"])
        try:
            path.lstat()
        except FileNotFoundError:
            present = False
        else:
            present = True
        if present or item.get("bytes") != entry["identity"]["bytes"]:
            raise HousekeepingError(f"completed_target_changed:{path}")
        if disposition == "recycle":
            from tools.recycle import recovery_entries, verify_recovery_entry

            recovered = recovery_entries(path)
            if not item.get("recovery") or any(
                not any(
                    record.get("metadata") == candidate["metadata"] and record.get("payload") == candidate["payload"]
                    for candidate in recovered
                )
                for record in item["recovery"]
            ):
                raise HousekeepingError(f"completed_recovery_unverified:{path}")
            for record in item["recovery"]:
                try:
                    verify_recovery_entry(path, record, entry["identity"]["recyclePayload"])
                except (OSError, ValueError, KeyError) as error:
                    raise HousekeepingError(f"completed_recovery_unverified:{path}:{error}") from error
    remaining = entries[len(completed) :]
    if journal.payload.get("pending") is not None:
        raise HousekeepingError(f"previous_apply_outcome_unconfirmed_review_journal:{journal.path}")
    # A different plan may have failed since this plan was saved. Check all
    # outstanding targets under exclusive_apply before the first mutation.
    # Published candidates already perform this check under their native guard.
    _assert_no_pending_apply(
        workspace, [Path(entry["path"]) for entry in remaining if entry["source"] != "published-candidate"]
    )
    for index, entry in enumerate(remaining, start=len(completed) + 1):
        if not isinstance(entry, dict):
            raise HousekeepingError("plan_entry_must_be_object")
        print(f"[housekeeping] preflight {index}/{len(entries)}: {entry['path']}", file=sys.stderr)
        _revalidate_entry(entry, workspace=workspace)
    for index, entry in enumerate(remaining, start=len(completed) + 1):
        print(f"[housekeeping] apply {index}/{len(entries)}: {entry['path']}", file=sys.stderr)
        path = _absolute(Path(str(entry["path"])))
        if entry["source"] == "published-candidate":
            # The handshake can wait for another owner. Its preflight snapshot
            # cannot authorize the target that exists after that wait.
            guard = guards.enter_context(_publication_guard(entry))
            _revalidate_entry(entry, workspace=workspace)
            _publication_recovery(path, Path(entry["publicationReceipt"]))
            if guard.poll() is not None:
                raise HousekeepingError("publication_consumer_active_or_unconfirmed")
        else:
            _revalidate_entry(entry, workspace=workspace)
        journal.begin(path)
        try:
            _unmount_entry_short_drives(entry)
            if disposition == "recycle":
                from tools.recycle import recycle_directory

                recovery = recycle_directory(path, expected_identity=entry["identity"]["recyclePayload"])
            else:
                shutil.rmtree(_windows_extended_path(path), onexc=remove_owned_readonly_file)
            journal.complete(
                {
                    "path": str(path),
                    "bytes": int(entry["identity"]["bytes"]),
                    **({"recovery": recovery} if disposition == "recycle" else {}),
                }
            )
        except BaseException as error:
            # The durable pending record survives even if saving the error fails.
            if journal.payload.get("pending") is not None:
                try:
                    from tools.recycle import RecycleUnconfirmedError

                    if isinstance(error, RecycleUnconfirmedError):
                        journal.payload["pending"]["recycle"] = {
                            "sourceAbsent": error.source_absent,
                            "candidates": error.recovery,
                            "expectedPayloadIdentity": error.expected_identity,
                            "verification": "unconfirmed",
                            "observationErrors": error.observation_errors,
                            "operationError": error.operation_error,
                        }
                    journal.failed(error)
                except OSError as journal_error:
                    error.add_note(f"housekeeping error receipt failed: {journal_error}")
            raise
    return {
        "schema": "docwen.housekeeping-apply-result.v1",
        "disposition": disposition,
        "spaceReclaimed": disposition == "delete",
        "planPath": str(_absolute(plan_path)),
        "planFingerprint": plan["planFingerprint"],
        "executionEnvironment": plan["executionEnvironment"],
        "removed": [item["path"] for item in journal.payload["completed"]],
        "removedEntries": journal.payload["completed"],
        "removedBytes": sum(item["bytes"] for item in journal.payload["completed"]),
        "progressPath": str(journal.path),
    }


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Create or apply a fail-closed DocWen housekeeping plan.")
    parser.add_argument("--workspace-root", type=Path)
    parser.add_argument("--target", action="append", type=Path, default=[])
    parser.add_argument("--reason")
    parser.add_argument(
        "--clean-deps",
        action="append",
        type=Path,
        default=[],
        metavar="PATH",
        help="Explicitly plan one .venv or node_modules directory.",
    )
    parser.add_argument("--failure-ttl-hours", type=float, default=72.0)
    parser.add_argument(
        "--max-age-hours",
        dest="failure_ttl_hours",
        type=float,
        default=argparse.SUPPRESS,
        help=argparse.SUPPRESS,
    )
    parser.add_argument("--failure-max-per-kind", type=int, default=2)
    parser.add_argument("--plan-output", type=Path)
    parser.add_argument("--disposition", choices=["delete", "recycle"], default=None)
    parser.add_argument("--apply-plan", type=Path)
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    if args.failure_ttl_hours < 0:
        print("workspace_cleanup_error:failure_ttl_hours_must_be_non_negative")
        return 2
    if args.failure_max_per_kind < 0:
        print("workspace_cleanup_error:failure_max_per_kind_must_be_non_negative")
        return 2
    if args.apply_plan is not None and (
        args.target
        or args.clean_deps
        or args.reason is not None
        or args.plan_output is not None
        or args.disposition is not None
    ):
        print("workspace_cleanup_error:apply_plan_is_mutually_exclusive_with_plan_generation")
        return 2
    try:
        workspace_root = resolve_workspace_root(
            Path(__file__).resolve().parents[1],
            explicit=args.workspace_root,
        )
        if args.apply_plan is not None:
            result = apply_saved_plan(args.apply_plan, workspace_root=workspace_root)
        else:
            result = create_plan(
                workspace_root=workspace_root,
                explicit_targets=tuple(args.target),
                reason=args.reason,
                clean_dependency_targets=tuple(args.clean_deps),
                failure_ttl=timedelta(hours=args.failure_ttl_hours),
                failure_max_per_kind=args.failure_max_per_kind,
                disposition=args.disposition,
            )
            if args.plan_output is not None:
                saved = save_plan(result, args.plan_output)
                result = {**result, "savedPlanPath": str(saved)}
    except (OSError, HousekeepingError, ValueError, json.JSONDecodeError) as error:
        print(f"workspace_cleanup_error:{error}")
        return 2
    print(json.dumps(result, ensure_ascii=False, sort_keys=True, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
