"""Doctor must report one canonical, path-free runtime health model."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

import pytest

pytestmark = pytest.mark.unit


def _projection(*, layout_available: bool = True) -> dict[str, Any]:
    route = {
        "id": "layout:pdf:md:convert",
        "operation": "conversion",
        "source": "pdf",
        "target": "md",
        "action": None,
        "plugin": "layout",
        "available": layout_available,
        "state": "available" if layout_available else "unavailable",
        "platforms": ["windows"],
        "platform_supported": True,
        "required_capabilities": ["python.pymupdf4llm"],
        "optional_capabilities": [],
        "missing_required_capabilities": [] if layout_available else ["python.pymupdf4llm"],
        "missing_optional_capabilities": [],
        "limitations": [] if layout_available else ["required_capability_unavailable:python.pymupdf4llm"],
        "options": [],
    }
    return {
        "contract": {"id": "docwen.runtime-capabilities", "version": 1},
        "runtime": {"state": "available", "platform": "windows"},
        "security": {
            "dependency_egress_guard": {
                "state": "enforced",
                "installed": True,
                "active": True,
                "scope": "docwen_python_process",
                "policy": "deny_dns_and_ip",
                "mechanism": "cpython_audit_hook",
                "bootstrap": "composition_root",
                "local_transports": ["windows_named_pipe", "unix_domain_socket"],
                "external_processes": "not_managed",
            }
        },
        "gates": [
            {
                "id": "python.pymupdf4llm",
                "kind": "python_module_with_resources",
                "label": "PyMuPDF4LLM",
                "available": layout_available,
                "reason": None if layout_available else "resource_hash_mismatch",
                "module": "pymupdf4llm",
            }
        ],
        "sources": [{"id": "pdf", "category": "layout", "available": layout_available, "routes": [route]}],
        "counts": {
            "sources": 1,
            "routes": 1,
            "available_routes": int(layout_available),
            "unavailable_routes": int(not layout_available),
            "actions": 0,
        },
    }


class _ConfigPort:
    def __init__(self, *, error: Exception | None = None) -> None:
        self._error = error

    def snapshot(self) -> dict[str, Any]:
        if self._error is not None:
            raise self._error
        return {"loaded": True}


class _Controller:
    def __init__(self, projection: dict[str, Any], *, config_error: Exception | None = None) -> None:
        self._projection = projection
        self.config_port = _ConfigPort(error=config_error)
        self.describe_calls = 0

    def describe_runtime_capabilities(self) -> dict[str, Any]:
        self.describe_calls += 1
        return self._projection

    def probe_runtime_work_directory(self) -> bool:
        return True

    def probe_output_directory(self, output_dir: str) -> str:
        return "ok"


def _args(*, json_mode: bool) -> argparse.Namespace:
    return argparse.Namespace(json=json_mode, quiet=json_mode, verbose=False)


def test_doctor_json_uses_canonical_projection_once(capsys: pytest.CaptureFixture[str]) -> None:
    from docwen_cli.commands.doctor import execute_doctor

    projection = _projection()
    controller = _Controller(projection)

    exit_code = execute_doctor(_args(json_mode=True), controller)
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 0
    assert controller.describe_calls == 1
    assert payload["success"] is True
    assert payload["command"] == "doctor"
    assert payload["data"]["all_ok"] is True
    assert payload["data"]["capability_summary"] == projection
    assert [check["id"] for check in payload["data"]["checks"]] == [
        "path.temp_directory",
        "path.runtime_directory",
        "config.load",
        "security.dependency_egress_guard",
    ]
    assert all(check["status"] == "ok" for check in payload["data"]["checks"])
    assert all(check["kind"] in {"path", "config", "security"} for check in payload["data"]["checks"])


def test_doctor_required_gate_failure_stays_in_capability_summary(capsys: pytest.CaptureFixture[str]) -> None:
    from docwen_cli.commands.doctor import execute_doctor

    projection = _projection(layout_available=False)
    controller = _Controller(projection)

    exit_code = execute_doctor(_args(json_mode=True), controller)
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 0
    assert payload["success"] is True
    assert payload["data"]["all_ok"] is True
    assert payload["data"]["capability_summary"] == projection
    assert payload["data"]["capability_summary"]["gates"][0]["available"] is False
    assert payload["data"]["capability_summary"]["sources"][0]["routes"][0]["available"] is False
    assert {check["id"] for check in payload["data"]["checks"]} == {
        "path.temp_directory",
        "path.runtime_directory",
        "config.load",
        "security.dependency_egress_guard",
    }
    assert "\\" not in json.dumps(payload["data"]["checks"])


def test_doctor_optional_gate_failure_does_not_fail_base_health(
    capsys: pytest.CaptureFixture[str],
) -> None:
    from docwen_cli.commands.doctor import execute_doctor

    projection = _projection()
    projection["gates"].append(
        {
            "id": "python.pillow_heif",
            "kind": "python_module",
            "label": "pillow-heif",
            "available": False,
            "reason": "module_not_available",
            "module": "pillow_heif",
        }
    )
    route = projection["sources"][0]["routes"][0]
    route["state"] = "available_with_limits"
    route["optional_capabilities"] = ["python.pillow_heif"]
    route["missing_optional_capabilities"] = ["python.pillow_heif"]
    route["limitations"] = ["optional_capability_unavailable:python.pillow_heif"]

    exit_code = execute_doctor(_args(json_mode=True), _Controller(projection))
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 0
    assert payload["data"]["all_ok"] is True
    assert payload["data"]["capability_summary"] == projection
    assert payload["data"]["capability_summary"]["gates"][-1]["available"] is False
    assert payload["data"]["capability_summary"]["sources"][0]["routes"][0]["available"] is True
    assert [check["id"] for check in payload["data"]["checks"]] == [
        "path.temp_directory",
        "path.runtime_directory",
        "config.load",
        "security.dependency_egress_guard",
    ]


def test_doctor_external_office_failure_does_not_fail_base_health(
    capsys: pytest.CaptureFixture[str],
) -> None:
    from docwen_cli.commands.doctor import execute_doctor

    projection = _projection()
    projection["gates"].append(
        {
            "id": "external_office.word",
            "kind": "external_office",
            "label": "Word-compatible Office backend",
            "available": False,
            "reason": "no_compatible_backend",
            "providers": [],
        }
    )
    office_route = {
        "id": "markdown:md:docx:convert",
        "operation": "conversion",
        "source": "md",
        "target": "docx",
        "action": None,
        "plugin": "markdown",
        "available": False,
        "state": "unavailable",
        "platforms": ["windows"],
        "platform_supported": True,
        "required_capabilities": ["external_office.word"],
        "optional_capabilities": [],
        "missing_required_capabilities": ["external_office.word"],
        "missing_optional_capabilities": [],
        "limitations": ["required_capability_unavailable:external_office.word"],
        "options": [],
    }
    projection["sources"].append({"id": "md", "category": "markup", "available": False, "routes": [office_route]})
    projection["counts"].update({"sources": 2, "routes": 2, "available_routes": 1, "unavailable_routes": 1})

    exit_code = execute_doctor(_args(json_mode=True), _Controller(projection))
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 0
    assert payload["data"]["all_ok"] is True
    assert payload["data"]["capability_summary"] == projection
    assert payload["data"]["capability_summary"]["gates"][-1]["available"] is False
    assert payload["data"]["capability_summary"]["sources"][-1]["routes"][0]["available"] is False
    assert [check["id"] for check in payload["data"]["checks"]] == [
        "path.temp_directory",
        "path.runtime_directory",
        "config.load",
        "security.dependency_egress_guard",
    ]


def test_doctor_config_failure_uses_stable_reason_not_exception_text(capsys: pytest.CaptureFixture[str]) -> None:
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.exit_codes import ExitCode

    secret_path = r"C:\Users\private\configs\software.toml"
    controller = _Controller(_projection(), config_error=OSError(secret_path))

    exit_code = execute_doctor(_args(json_mode=True), controller)
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == int(ExitCode.UNAVAILABLE)
    config = next(check for check in payload["data"]["checks"] if check["id"] == "config.load")
    assert config["reason"] == "config_load_failed"
    assert secret_path not in json.dumps(payload, ensure_ascii=False)


def test_doctor_fails_when_dependency_egress_guard_is_not_enforced(
    capsys: pytest.CaptureFixture[str],
) -> None:
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.exit_codes import ExitCode

    projection = _projection()
    projection["security"]["dependency_egress_guard"].update(
        {"state": "installed", "active": False},
    )

    exit_code = execute_doctor(_args(json_mode=True), _Controller(projection))
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == int(ExitCode.UNAVAILABLE)
    assert payload["data"]["all_ok"] is False
    guard = next(check for check in payload["data"]["checks"] if check["id"] == "security.dependency_egress_guard")
    assert guard["status"] == "fail"
    assert guard["reason"] == "not_enforced"


def test_temp_probe_does_not_return_the_host_path(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from docwen_cli.commands import doctor

    monkeypatch.setattr(doctor.tempfile, "gettempdir", lambda: str(tmp_path))

    check = doctor._check_temp_directory()

    assert check.ok is True
    assert check.id == "path.temp_directory"
    assert str(tmp_path) not in json.dumps(check.to_dict())


def test_doctor_temp_failure_is_typed_path_free_and_nonzero(
    capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    from docwen_cli.commands import doctor
    from docwen_cli.exit_codes import ExitCode

    secret_path = r"C:\Users\private\AppData\Local\Temp"

    def _fail_probe(*args: Any, **kwargs: Any) -> tuple[int, str]:
        del args, kwargs
        raise OSError(secret_path)

    monkeypatch.setattr(doctor.tempfile, "mkstemp", _fail_probe)

    exit_code = doctor.execute_doctor(_args(json_mode=True), _Controller(_projection()))
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == int(ExitCode.UNAVAILABLE)
    assert payload["success"] is True
    assert payload["data"]["all_ok"] is False
    temp = next(check for check in payload["data"]["checks"] if check["id"] == "path.temp_directory")
    assert temp["kind"] == "path"
    assert temp["status"] == "fail"
    assert temp["reason"] == "not_writable"
    assert secret_path not in json.dumps(payload, ensure_ascii=False)


@pytest.mark.parametrize(
    ("locale", "title", "checks", "success", "capabilities", "available"),
    [
        ("zh_CN", "DocWen · 博文简记 — 环境诊断", "基础检查", "基础检查通过", "运行时能力", "1/1 可用"),
        ("zh_TW", "DocWen · 博文簡記 — 環境診斷", "基本檢查", "基本檢查通過", "執行環境功能", "1/1 可用"),
        (
            "en_US",
            "DocWen — Run diagnostics",
            "Basic checks",
            "Basic checks passed",
            "Runtime capabilities",
            "1/1 available",
        ),
    ],
)
def test_doctor_text_reports_runtime_counts(
    capsys: pytest.CaptureFixture[str],
    locale: str,
    title: str,
    checks: str,
    success: str,
    capabilities: str,
    available: str,
) -> None:
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.i18n import get_cli_locale, init_cli_locale

    previous = get_cli_locale()
    try:
        init_cli_locale(locale)
        exit_code = execute_doctor(_args(json_mode=False), _Controller(_projection()))
    finally:
        init_cli_locale(previous)
    output = capsys.readouterr().out

    assert exit_code == 0
    assert output.startswith(title + "\n")
    assert f"── {checks} ──" in output
    assert f"✓ {success}" in output
    assert f"── {capabilities} ──" in output
    assert available in output


def test_main_doctor_without_runtime_is_typed_failure(capsys: pytest.CaptureFixture[str]) -> None:
    from docwen_cli.exit_codes import ExitCode
    from docwen_cli.main import main

    exit_code = main(["doctor", "--json", "--quiet"])
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == int(ExitCode.UNAVAILABLE)
    assert payload["success"] is False
    assert payload["error"]["code"] == "capability_unavailable"


def test_main_doctor_uses_injected_controller(capsys: pytest.CaptureFixture[str]) -> None:
    from docwen_cli.main import main

    controller = _Controller(_projection())
    exit_code = main(["doctor", "--json", "--quiet"], controller=controller)
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 0
    assert payload["data"]["all_ok"] is True
    assert controller.describe_calls == 1


def test_doctor_probes_runtime_work_folder_without_leaking_private_paths(capsys, tmp_path):
    from docwen_cli.commands.doctor import execute_doctor

    class Controller(_Controller):
        def probe_runtime_work_directory(self):
            self.probes += 1
            return True

    controller = Controller(_projection())
    controller.probes = 0
    assert execute_doctor(_args(json_mode=True), controller) == 0
    payload = json.loads(capsys.readouterr().out)
    checks = payload["data"]["checks"]
    assert controller.probes == 1
    assert [item["id"] for item in checks] == [
        "path.temp_directory",
        "path.runtime_directory",
        "config.load",
        "security.dependency_egress_guard",
    ]
    assert all(item["status"] == "ok" for item in checks)
    assert str(tmp_path) not in json.dumps(checks)


def test_doctor_runtime_work_folder_denial_has_stable_reason(capsys):
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.exit_codes import ExitCode

    class Controller(_Controller):
        def probe_runtime_work_directory(self):
            raise PermissionError("C:/Users/private/blocked-work-folder")

    assert execute_doctor(_args(json_mode=True), Controller(_projection())) == int(ExitCode.UNAVAILABLE)
    payload = json.loads(capsys.readouterr().out)
    check = next(item for item in payload["data"]["checks"] if item["id"] == "path.runtime_directory")
    assert check["status"] == "fail"
    assert check["reason"] == "not_writable"
    assert "private" not in json.dumps(payload)


def test_doctor_output_directory_probe_is_opt_in_and_path_free(capsys, tmp_path) -> None:
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.exit_codes import ExitCode

    args = _args(json_mode=True)
    args.output_dir = str(tmp_path / "out")
    controller = _Controller(_projection())
    assert execute_doctor(args, controller) == 0
    payload = json.loads(capsys.readouterr().out)
    check = next(item for item in payload["data"]["checks"] if item["id"] == "path.output_directory")
    assert check["status"] == "ok"
    assert str(tmp_path) not in json.dumps(payload["data"]["checks"])

    class Blocked(_Controller):
        def probe_output_directory(self, output_dir: str) -> str:
            return "atomic_publish_unsupported"

    assert execute_doctor(args, Blocked(_projection())) == int(ExitCode.UNAVAILABLE)
    payload = json.loads(capsys.readouterr().out)
    check = next(item for item in payload["data"]["checks"] if item["id"] == "path.output_directory")
    assert check["reason"] == "atomic_publish_unsupported"


def test_doctor_without_output_dir_does_not_probe_output(capsys) -> None:
    from docwen_cli.commands.doctor import execute_doctor

    class Controller(_Controller):
        def probe_output_directory(self, output_dir: str) -> str:
            raise AssertionError("must remain opt-in")

    args = _args(json_mode=True)
    args.output_dir = None
    assert execute_doctor(args, Controller(_projection())) == 0
    capsys.readouterr()


@pytest.mark.parametrize(
    "failure",
    [ModuleNotFoundError("private_module"), RuntimeError("C:/Users/private/work")],
)
def test_doctor_runtime_probe_internal_errors_are_not_permission_failures(capsys, failure: Exception) -> None:
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.exit_codes import ExitCode

    class Controller(_Controller):
        def probe_runtime_work_directory(self):
            raise failure

    assert execute_doctor(_args(json_mode=True), Controller(_projection())) == int(ExitCode.UNAVAILABLE)
    payload = json.loads(capsys.readouterr().out)
    check = next(item for item in payload["data"]["checks"] if item["id"] == "path.runtime_directory")
    assert check["status"] == "fail"
    assert check["reason"] == "probe_failed"
    assert "private" not in json.dumps(payload)


@pytest.mark.parametrize(
    "failure",
    [ModuleNotFoundError("private_module"), RuntimeError("C:/Users/private/output")],
)
def test_doctor_output_probe_internal_errors_are_not_permission_failures(capsys, tmp_path, failure: Exception) -> None:
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.exit_codes import ExitCode

    class Controller(_Controller):
        def probe_output_directory(self, output_dir: str) -> str:
            raise failure

    args = _args(json_mode=True)
    args.output_dir = str(tmp_path)
    assert execute_doctor(args, Controller(_projection())) == int(ExitCode.UNAVAILABLE)
    payload = json.loads(capsys.readouterr().out)
    check = next(item for item in payload["data"]["checks"] if item["id"] == "path.output_directory")
    assert check["status"] == "fail"
    assert check["reason"] == "probe_failed"
    assert "private" not in json.dumps(payload)


def test_doctor_rejects_unrecognized_output_probe_reasons_without_leaking_them(capsys, tmp_path) -> None:
    from docwen_cli.commands.doctor import execute_doctor
    from docwen_cli.exit_codes import ExitCode

    class Controller(_Controller):
        def probe_output_directory(self, output_dir: str) -> str:
            return "C:/Users/private/unexpected-result"

    args = _args(json_mode=True)
    args.output_dir = str(tmp_path)
    assert execute_doctor(args, Controller(_projection())) == int(ExitCode.UNAVAILABLE)
    payload = json.loads(capsys.readouterr().out)
    check = next(item for item in payload["data"]["checks"] if item["id"] == "path.output_directory")
    assert check["reason"] == "probe_failed"
    assert "private" not in json.dumps(payload)
