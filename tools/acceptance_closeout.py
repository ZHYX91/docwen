from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import stat
import sys
import tempfile
from collections.abc import Callable, Iterator
from contextlib import contextmanager
from datetime import UTC, datetime
from pathlib import Path, PureWindowsPath
from typing import Any

if __package__ in {None, ""}:
    _BOOTSTRAP_ROOT = Path(__file__).resolve().parents[1]
    if str(_BOOTSTRAP_ROOT) not in sys.path:
        sys.path.insert(0, str(_BOOTSTRAP_ROOT))

from tools import workspace_cleanup
from tools.recycle_payload import plain_reader
from tools.workspace_root import resolve_workspace_root

RECEIPT_SCHEMA = "docwen.acceptance-receipt.v1"
_TOKEN = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$")
_SHA256 = re.compile(r"^[0-9a-f]{64}$")


class AcceptanceCloseoutError(ValueError):
    """A raw acceptance run could not be closed without weakening identity."""


_Identity = tuple[int, int, str]


@contextmanager
def _claim_receipt(receipt: Path) -> Iterator[Callable[[], None]]:
    # Claim the actual filename, including case and delimiter aliases. An old
    # staging file or interrupted claim is evidence, never reusable scratch.
    claim = receipt.with_name(f".{receipt.name}.tmp")
    try:
        claim.mkdir(mode=0o700)
    except FileExistsError as error:
        raise AcceptanceCloseoutError(f"receipt_claim_exists:{claim}") from error
    original = claim.lstat()

    def verify() -> None:
        if not os.path.samestat(original, claim.lstat()):
            raise AcceptanceCloseoutError(f"receipt_claim_changed:{claim}")

    try:
        if os.path.lexists(receipt):
            raise AcceptanceCloseoutError(f"receipt_exists:{receipt}")
        yield verify
    finally:
        verify()
        claim.rmdir()


def _require_version(path: Path, expected: _Identity) -> None:
    try:
        observed = _read_input(path, boundary=path.parent, evidence=False)[1]
    except (OSError, ValueError) as error:
        raise AcceptanceCloseoutError(f"closeout_record_changed:{path}") from error
    if observed != expected:
        raise AcceptanceCloseoutError(f"closeout_record_changed:{path}")


def _atomic_json(path: Path, payload: dict[str, Any], *, previous: _Identity | None = None) -> _Identity:
    content = (json.dumps(payload, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")
    with tempfile.NamedTemporaryFile(dir=path.parent, prefix=".closeout-", suffix=".tmp", delete=False) as stream:
        temporary = Path(stream.name)
        stream.write(content)
        stream.flush()
        os.fsync(stream.fileno())
        metadata = os.fstat(stream.fileno())
    version = (metadata.st_dev, metadata.st_ino, hashlib.sha256(content).hexdigest())
    _require_version(temporary, version)
    try:
        if previous is None:
            # Publish complete bytes without ever replacing an existing entry.
            try:
                os.link(temporary, path)
            except FileExistsError as error:
                raise AcceptanceCloseoutError(f"receipt_exists:{path}") from error
            if not os.path.samestat(metadata, temporary.lstat()):
                raise AcceptanceCloseoutError(f"closeout_record_changed:{temporary}")
            temporary.unlink()
        else:
            _require_version(path, previous)
            temporary.replace(path)
    except OSError as error:
        error.add_note(f"Closeout staging path: {temporary}")
        raise
    except AcceptanceCloseoutError:
        _require_version(temporary, version)
        temporary.unlink()
        raise
    _require_version(path, version)
    return version


def _validate_token(value: str, *, field: str) -> str:
    if not _TOKEN.fullmatch(value):
        raise AcceptanceCloseoutError(f"invalid_{field}:{value}")
    return value


def _validate_subject(*, name: str, sha256: str, size: int) -> dict[str, object]:
    if not name or Path(name).name != name:
        raise AcceptanceCloseoutError(f"invalid_subject_name:{name}")
    if not _SHA256.fullmatch(sha256):
        raise AcceptanceCloseoutError(f"invalid_subject_sha256:{sha256}")
    if size < 0:
        raise AcceptanceCloseoutError(f"invalid_subject_bytes:{size}")
    return {"name": name, "bytes": size, "sha256": sha256}


def _managed_boundary(run_root: Path, *, workspace_root: Path) -> Path:
    for managed in workspace_cleanup._managed_roots(workspace_root):
        if not managed.exists():
            continue
        boundary = managed.resolve(strict=True)
        if run_root == boundary or boundary in run_root.parents:
            if run_root == boundary:
                raise AcceptanceCloseoutError(f"managed_root_itself_not_a_run:{run_root}")
            return boundary
    openclaw = workspace_cleanup._openclaw_failure_boundary(run_root, workspace=workspace_root)
    if openclaw is not None:
        return openclaw
    raise AcceptanceCloseoutError(f"run_outside_managed_scratch:{run_root}")


def _read_input(path: Path, *, boundary: Path, evidence: bool) -> tuple[bytes, tuple[int, int, str]]:
    try:
        metadata = path.lstat()
        if (
            not stat.S_ISREG(metadata.st_mode)
            or metadata.st_nlink != 1
            or not workspace_cleanup._chain_is_plain(path, boundary=boundary)
        ):
            raise AcceptanceCloseoutError(f"plain_closeout_file_required:{path}")
        with plain_reader(path, metadata) as stream:
            content = stream.read(65537 if evidence else -1)
    except OSError as error:
        raise AcceptanceCloseoutError(f"closeout_input_unreadable:{path}") from error
    if evidence and len(content) > 65536:
        raise AcceptanceCloseoutError("evidence_too_large")
    return content, (metadata.st_dev, metadata.st_ino, hashlib.sha256(content).hexdigest())


def _bind_run(
    plan: dict[str, Any],
    *,
    run: Path,
    root: os.stat_result,
    boundary: Path,
    inputs: dict[Path, tuple[int, int, str]],
) -> dict[str, Any]:
    entries = plan["entries"]
    if len(entries) != 1 or entries[0]["path"] != str(run):
        raise AcceptanceCloseoutError("closeout_target_changed")
    identity = entries[0]["identity"]
    if (identity["rootDevice"], identity["rootInode"]) != (root.st_dev, root.st_ino):
        raise AcceptanceCloseoutError("closeout_root_changed")
    marker = run / workspace_cleanup.LEASE_NAME
    leases = [lease for lease in identity["leases"] if lease["path"] == marker.name]
    if len(leases) != 1 or leases[0]["root"] != str(run) or leases[0]["sha256"] != inputs[marker][2]:
        raise AcceptanceCloseoutError("closeout_lease_changed")
    # Housekeeping revalidates the planned tree. Bind its baseline to the original
    # receipt inputs, including replacements with equal bytes.
    if not os.path.samestat(root, run.lstat()):
        raise AcceptanceCloseoutError("closeout_root_changed")
    for path, expected in inputs.items():
        if _read_input(path, boundary=boundary if path == marker else run, evidence=path != marker)[1] != expected:
            raise AcceptanceCloseoutError(f"closeout_input_changed:{path}")
    return identity


def close_run(
    *,
    workspace_root: Path,
    run_root: Path,
    candidate_id: str,
    gate: str,
    subject_name: str,
    subject_sha256: str,
    subject_bytes: int,
    limitations: tuple[str, ...] = (),
    result: str = "passed",
    reason: str = "",
    disposition: str | None = None,
    evidence_files: tuple[str, ...] = (),
) -> Path:
    workspace = resolve_workspace_root(Path(__file__).resolve().parents[1], explicit=workspace_root)
    candidate = _validate_token(candidate_id, field="candidate_id")
    gate_name = _validate_token(gate, field="gate")
    subject = _validate_subject(name=subject_name, sha256=subject_sha256, size=subject_bytes)
    requested_run = Path(os.path.abspath(run_root))
    run = requested_run.resolve(strict=True)
    if requested_run != run or ".." in run_root.parts:
        raise AcceptanceCloseoutError(f"linked_acceptance_run:{requested_run}")
    root = run.lstat()
    boundary = _managed_boundary(run, workspace_root=workspace)
    if not workspace_cleanup._chain_is_plain(requested_run, boundary=boundary):
        raise AcceptanceCloseoutError(f"linked_acceptance_run:{requested_run}")

    marker = run / workspace_cleanup.LEASE_NAME
    try:
        raw, marker_identity = _read_input(marker, boundary=boundary, evidence=False)
        lease = json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise AcceptanceCloseoutError(f"run_lease_unreadable:{run}") from error
    if not isinstance(lease, dict):
        raise AcceptanceCloseoutError(f"run_lease_not_object:{run}")
    if lease.get("root") != str(run) or not str(lease.get("owner", "")).startswith("docwen."):
        raise AcceptanceCloseoutError(f"run_lease_identity_mismatch:{run}")
    if not workspace_cleanup._valid_lease_pid(lease.get("pid")):
        raise AcceptanceCloseoutError(f"invalid_lease_pid:{run}")
    state = str(lease.get("state", "")).casefold()
    if result not in {"passed", "failed", "superseded"}:
        raise AcceptanceCloseoutError("invalid_result")
    if result == "passed" and state not in workspace_cleanup.SUCCESS_STATES:
        raise AcceptanceCloseoutError(f"run_not_success_terminal:{run}:{state}")
    if result != "passed":
        allowed = workspace_cleanup.SUCCESS_STATES | workspace_cleanup.FAILURE_STATES | {"retained-manual"}
        if state not in allowed or (result == "failed" and state not in workspace_cleanup.FAILURE_STATES):
            raise AcceptanceCloseoutError(f"run_not_terminal:{run}:{state}")
        if not reason.strip():
            raise AcceptanceCloseoutError("nonpassing_closeout_reason_required")
    if workspace_cleanup._lease_process_alive(lease):
        raise AcceptanceCloseoutError(f"run_owner_still_alive:{run}:{lease.get('pid')}")

    if len(evidence_files) > 8:
        raise AcceptanceCloseoutError("too_many_evidence_files")
    evidence: list[dict[str, Any]] = []
    inputs = {marker: marker_identity}
    for relative in evidence_files:
        path = run / relative
        if (
            PureWindowsPath(relative).anchor
            or ".." in PureWindowsPath(relative).parts
            or ":" in relative
            or run not in path.parents
        ):
            raise AcceptanceCloseoutError("evidence_path_outside_run")
        if any(part.casefold().startswith(".env") for part in Path(relative).parts):
            raise AcceptanceCloseoutError("credential_evidence_forbidden")
        content, observed = _read_input(path, boundary=run, evidence=True)
        if inputs.setdefault(path, observed) != observed:
            raise AcceptanceCloseoutError("closeout_input_changed")
        evidence.append({"path": relative, "bytes": len(content), "text": content.decode("utf-8")})
    receipt = workspace / "acceptance" / f"{candidate}--{gate_name}.json"
    generated_at = datetime.now(UTC).isoformat().replace("+00:00", "Z")
    payload: dict[str, Any] = {
        "schema": RECEIPT_SCHEMA,
        "candidateId": candidate,
        "gate": gate_name,
        "result": result,
        "reason": reason,
        "originalLease": lease,
        "evidence": evidence,
        "generatedAt": generated_at,
        "subject": subject,
        "runSummary": None,
        "limitations": list(limitations),
        "rawRunRemoved": False,
    }

    stamp = datetime.now(UTC).strftime("%Y%m%dT%H%M%S%fZ")
    diagnostics = workspace / "diagnostics"
    provisional = diagnostics / f"acceptance-closeout-{candidate}-{gate_name}-{stamp}.json"
    plan_path = diagnostics / f"acceptance-closeout-plan-{candidate}-{gate_name}-{stamp}.json"
    with _claim_receipt(receipt) as verify_claim:
        original = _atomic_json(provisional, payload)
        version = _atomic_json(receipt, payload)
        try:
            payload["cleanupStage"] = "preflight"
            plan = workspace_cleanup.create_plan(
                workspace_root=workspace,
                explicit_targets=(run,),
                reason=f"acceptance closeout {candidate}/{gate_name}: {result} {reason}",
                disposition=disposition,
            )
            _bind_run(plan, run=run, root=root, boundary=boundary, inputs=inputs)
            fingerprint = plan["planFingerprint"]
            workspace_cleanup.save_plan(plan, plan_path)
            plan_version = _read_input(plan_path, boundary=diagnostics, evidence=False)[1]
            saved = workspace_cleanup.load_plan(plan_path, workspace_root=workspace)
            if saved["planFingerprint"] != fingerprint:
                raise AcceptanceCloseoutError("closeout_plan_changed")
            identity = _bind_run(saved, run=run, root=root, boundary=boundary, inputs=inputs)
            payload["runSummary"] = {
                key: identity[key] for key in ("bytes", "files", "directories", "contentSha256", "metadataSha256")
            }
            payload["cleanupStage"] = "apply"
            _require_version(provisional, original)
            _require_version(plan_path, plan_version)
            verify_claim()
            version = _atomic_json(receipt, payload, previous=version)
            verify_claim()
            _require_version(receipt, version)
            payload["cleanup"] = workspace_cleanup.apply_saved_plan(plan_path, workspace_root=workspace)
        except Exception as error:
            payload["cleanupError"] = f"{type(error).__name__}: {error}"
            payload["rawRunRemoved"] = payload["cleanupStage"] == "apply" and not run.exists()
            try:
                verify_claim()
                _atomic_json(receipt, payload, previous=version)
            except (OSError, ValueError) as recording_error:
                error.add_note(f"Could not update closeout receipt: {recording_error}")
            raise
        verify_claim()
        payload["rawRunRemoved"] = True
        payload["cleanupStage"] = "complete"
        _atomic_json(receipt, payload, previous=version)
        _require_version(plan_path, plan_version)
        _require_version(provisional, original)
        plan_path.unlink()
        provisional.unlink()
    return receipt


def parser() -> argparse.ArgumentParser:
    result = argparse.ArgumentParser(description=__doc__)
    result.add_argument("--workspace-root", type=Path, required=True)
    result.add_argument("--run-root", type=Path, required=True)
    result.add_argument("--candidate-id", required=True)
    result.add_argument("--gate", required=True)
    result.add_argument("--subject-name", required=True)
    result.add_argument("--subject-sha256", required=True)
    result.add_argument("--subject-bytes", type=int, required=True)
    result.add_argument("--limitation", action="append", default=[])
    result.add_argument("--result", choices=["passed", "failed", "superseded"], default="passed")
    result.add_argument("--reason", default="")
    result.add_argument("--disposition", choices=["delete", "recycle"], default=None)
    result.add_argument(
        "--evidence",
        action="append",
        default=[],
        help="Relative UTF-8 summary file inside the run (up to 64 KiB each, eight files).",
    )
    return result


def main(argv: list[str] | None = None) -> int:
    args = parser().parse_args(argv)
    try:
        receipt = close_run(
            workspace_root=args.workspace_root,
            run_root=args.run_root,
            candidate_id=args.candidate_id,
            gate=args.gate,
            subject_name=args.subject_name,
            subject_sha256=args.subject_sha256,
            subject_bytes=args.subject_bytes,
            limitations=tuple(args.limitation),
            result=args.result,
            reason=args.reason,
            disposition=args.disposition,
            evidence_files=tuple(args.evidence),
        )
    except (AcceptanceCloseoutError, workspace_cleanup.HousekeepingError, OSError, ValueError) as error:
        print(f"acceptance_closeout_error:{error}", file=sys.stderr)
        return 2
    print(f"acceptance_receipt:{receipt}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
