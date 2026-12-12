"""Doctor command backed by the canonical runtime capability projection.

The command performs local health probes exactly once and reports the runtime
composition without rebuilding a second source/gate model inside the CLI.
Machine output intentionally contains stable identifiers and reason codes, not
host filesystem paths or raw exception strings.
"""

from __future__ import annotations

import argparse
import contextlib
import os
import tempfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

from docwen_cli.capabilities import runtime_capability_projection
from docwen_cli.exit_codes import ExitCode
from docwen_cli.i18n import cli_t
from docwen_cli.parser import get_common_parser


@dataclass(frozen=True, slots=True)
class DoctorCheck:
    """One path-free diagnostic result."""

    id: str
    kind: str
    label: str
    status: str
    reason: str | None = None

    @property
    def ok(self) -> bool:
        return self.status == "ok"

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _check_temp_directory() -> DoctorCheck:
    """Verify the process can create and remove a file in its temp directory."""

    probe_path: Path | None = None
    try:
        temp_dir = Path(tempfile.gettempdir())
        if not temp_dir.is_dir():
            return DoctorCheck(
                id="path.temp_directory",
                kind="path",
                label="Temporary directory",
                status="fail",
                reason="not_directory",
            )
        descriptor, raw_path = tempfile.mkstemp(prefix=".docwen-doctor-", dir=temp_dir)
        os.close(descriptor)
        probe_path = Path(raw_path)
        probe_path.write_bytes(b"ok")
        probe_path.unlink()
    except OSError:
        if probe_path is not None:
            with contextlib.suppress(OSError):
                probe_path.unlink(missing_ok=True)
        return DoctorCheck(
            id="path.temp_directory",
            kind="path",
            label="Temporary directory",
            status="fail",
            reason="not_writable",
        )
    return DoctorCheck(
        id="path.temp_directory",
        kind="path",
        label="Temporary directory",
        status="ok",
    )


def _check_config(controller: Any) -> DoctorCheck:
    """Exercise the injected config port without exposing configuration values."""

    config_port = getattr(controller, "config_port", None)
    if config_port is None:
        return DoctorCheck(
            id="config.load",
            kind="config",
            label="Configuration",
            status="fail",
            reason="config_port_unavailable",
        )
    snapshot = getattr(config_port, "snapshot", None)
    if not callable(snapshot):
        return DoctorCheck(
            id="config.load",
            kind="config",
            label="Configuration",
            status="fail",
            reason="config_snapshot_unavailable",
        )
    try:
        result = snapshot()
    except Exception:
        return DoctorCheck(
            id="config.load",
            kind="config",
            label="Configuration",
            status="fail",
            reason="config_load_failed",
        )
    if not isinstance(result, dict):
        return DoctorCheck(
            id="config.load",
            kind="config",
            label="Configuration",
            status="fail",
            reason="config_snapshot_invalid",
        )
    return DoctorCheck(
        id="config.load",
        kind="config",
        label="Configuration",
        status="ok",
    )


def _check_dependency_egress_guard(projection: dict[str, Any]) -> DoctorCheck:
    """Confirm that this command is running inside the enforced bundle guard."""

    security = projection.get("security")
    guard = security.get("dependency_egress_guard") if isinstance(security, dict) else None
    if not isinstance(guard, dict):
        return DoctorCheck(
            id="security.dependency_egress_guard",
            kind="security",
            label="Dependency egress guard",
            status="fail",
            reason="status_unavailable",
        )
    enforced = guard.get("state") == "enforced" and guard.get("installed") is True and guard.get("active") is True
    return DoctorCheck(
        id="security.dependency_egress_guard",
        kind="security",
        label="Dependency egress guard",
        status="ok" if enforced else "fail",
        reason=None if enforced else "not_enforced",
    )


def _check_runtime_work_directory(controller: Any) -> DoctorCheck | None:
    """Probe the actual runtime work root, never exposing its physical path."""
    probe = getattr(controller, "probe_runtime_work_directory", None)
    if not callable(probe):
        return None
    failure_reason = "not_writable"
    try:
        result = probe()
    except OSError:
        result = False
    except Exception:
        result = False
        failure_reason = "probe_failed"
    if result is None:
        return None
    return DoctorCheck(
        id="path.runtime_directory",
        kind="path",
        label="Runtime work directory",
        status="ok" if result is True else "fail",
        reason=None if result is True else failure_reason,
    )


def _check_output_directory(controller: Any, output_dir: str) -> DoctorCheck | None:
    probe = getattr(controller, "probe_output_directory", None)
    if not callable(probe):
        return None
    try:
        reason = probe(output_dir)
    except OSError:
        reason = "not_writable"
    except Exception:
        reason = "probe_failed"
    if reason is None:
        return None
    allowed = {"invalid_path", "atomic_publish_unsupported", "not_writable", "probe_failed"}
    status = "ok" if reason == "ok" else "fail"
    failure_reason = None
    if status == "fail":
        failure_reason = reason if isinstance(reason, str) and reason in allowed else "probe_failed"
    return DoctorCheck(
        id="path.output_directory",
        kind="path",
        label="Selected output directory",
        status=status,
        reason=failure_reason,
    )


def collect_doctor_checks(
    controller: Any, projection: dict[str, Any], *, output_dir: str | None = None
) -> list[DoctorCheck]:
    """Collect path-free health checks without duplicating runtime root selection."""

    checks = [_check_temp_directory()]
    runtime_check = _check_runtime_work_directory(controller)
    if runtime_check is not None:
        checks.append(runtime_check)
    if output_dir:
        output_check = _check_output_directory(controller, output_dir)
        if output_check is not None:
            checks.append(output_check)
    checks.extend((_check_config(controller), _check_dependency_egress_guard(projection)))
    return checks


def _print_capability_text(projection: dict[str, Any]) -> None:
    """Print a concise human view of the canonical runtime projection."""

    runtime = projection["runtime"]
    counts = projection["counts"]
    print(f"\n── {cli_t('cli.messages.capabilities')} ──")
    print(f"  {cli_t('cli.messages.platform')}: {runtime.get('platform', 'unknown')}")
    security = projection.get("security", {})
    guard = security.get("dependency_egress_guard", {}) if isinstance(security, dict) else {}
    if isinstance(guard, dict):
        print(f"  {cli_t('cli.messages.guard')}: {guard.get('state', 'unknown')}")
        print(f"  {cli_t('cli.messages.external')}: {guard.get('external_processes', 'unknown')}")
    available = cli_t("cli.messages.available", count=counts.get("available_routes", 0), total=counts.get("routes", 0))
    print(
        f"  {cli_t('cli.messages.routes')}: {available}  |  {cli_t('cli.messages.unavailable')}: {counts.get('unavailable_routes', 0)}"
    )

    unavailable_sources: list[str] = []
    for source in projection["sources"]:
        if not isinstance(source, dict):
            continue
        routes = source.get("routes", [])
        if not isinstance(routes, list):
            continue
        if routes and not any(isinstance(route, dict) and route.get("available") is True for route in routes):
            unavailable_sources.append(str(source.get("id", "unknown")))
    if unavailable_sources:
        print(f"  {cli_t('cli.messages.unsupported')}: {', '.join(sorted(unavailable_sources))}")


def register_doctor_parser(subparsers: Any) -> argparse.ArgumentParser:
    """Register the ``doctor`` command."""

    parser = subparsers.add_parser(
        "doctor",
        parents=[get_common_parser()],
        help=cli_t("cli.help.doctor"),
    )
    parser.add_argument("--output-dir", metavar="DIR", help=cli_t("cli.help.doctor_output_dir"))
    return parser


def execute_doctor(args: argparse.Namespace, controller: Any = None) -> int:
    """Execute diagnostics against one initialized runtime composition."""

    projection = runtime_capability_projection(controller)
    checks = collect_doctor_checks(
        controller,
        projection,
        output_dir=getattr(args, "output_dir", None),
    )
    all_ok = all(check.ok for check in checks)
    data = {
        "checks": [check.to_dict() for check in checks],
        "all_ok": all_ok,
        "capability_summary": projection,
    }

    if bool(getattr(args, "json", False)):
        from docwen_cli.presenters.json_presenter import JsonPresenter

        JsonPresenter().present_data("doctor", data, success=True)
    else:
        print(f"{cli_t('common.app_name')} — {cli_t('cli.help.doctor')}\n")
        print(f"── {cli_t('cli.messages.checks')} ──")
        labels = {
            "path.temp_directory": cli_t("cli.messages.temp_dir"),
            "path.runtime_directory": cli_t("cli.messages.runtime_dir"),
            "path.output_directory": cli_t("cli.messages.output_dir"),
            "config.load": cli_t("cli.messages.configuration"),
            "security.dependency_egress_guard": cli_t("cli.messages.guard"),
        }
        for check in checks:
            marker = "[OK]" if check.ok else "[FAIL]"
            reason = f": {check.reason}" if check.reason else ""
            print(f"  {marker}  {labels.get(check.id, check.label)} ({check.id}){reason}")
        if all_ok:
            print(f"\n✓ {cli_t('cli.messages.checks_ok')}")
        else:
            print(f"\n✗ {cli_t('cli.messages.checks_failed')}")
        _print_capability_text(projection)

    return int(ExitCode.OK if all_ok else ExitCode.UNAVAILABLE)
