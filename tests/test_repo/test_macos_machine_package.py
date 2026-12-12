"""Exercise both archive paths and the publication gate without requiring a Mac."""

from __future__ import annotations

import hashlib
import json
import shutil
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pytest
from docx import Document
from scripts.release import macos_functional, macos_package, verify_packaged_cli, verify_packaged_gui
from scripts.release.publication_contract import PublicationError

pytestmark = pytest.mark.contract


@pytest.mark.parametrize("fault", ["none", "protocol", "timeout", "missing", "payload", "archive"])
def test_mac_machine_checks_both_extracted_archives_before_publication(tmp_path: Path, monkeypatch, fault: str):
    repo = macos_package.REPO
    manifest = Path("release/macos-production-manifest.v1.json")
    (tmp_path / "release").mkdir()
    for name in (manifest, Path("pyproject.toml"), Path("uv.lock")):
        shutil.copyfile(repo / name, tmp_path / name)
    contract = macos_package.read_contract(tmp_path / manifest)
    version = contract["product"]["version"]
    cli = tmp_path / f"DocWenCLI_v{version}_macos-arm64"
    cli.mkdir()
    (cli / "DocWenCLI").write_bytes(b"cli-only")
    monkeypatch.setattr(macos_package, "REPO", tmp_path)
    monkeypatch.setattr(
        macos_package,
        "platform",
        SimpleNamespace(
            system=lambda: "Darwin", machine=lambda: "arm64", mac_ver=lambda: ("15",), python_version=lambda: "3.12"
        ),
    )
    monkeypatch.setattr(macos_package.importlib.metadata, "version", lambda _: "test")
    monkeypatch.setattr(macos_package, "command", lambda *a, **kw: "test")
    monkeypatch.setattr(macos_package, "verify_signatures", lambda *a, **kw: {})
    monkeypatch.setattr(macos_package, "sign_payload", lambda _: None)
    monkeypatch.setattr(macos_package, "copy_first_open_guides", lambda _: None)
    monkeypatch.setattr(macos_package, "run_cases", lambda *a: [])
    monkeypatch.setattr(verify_packaged_gui, "_verify_settings_smoke_report", lambda _: {})

    def compose(_payload, root, _version):
        app = root / "DocWen.app"
        payload = app / "Contents/Resources/payload"
        payload.mkdir(parents=True)
        (payload / "DocWenCLI").write_bytes(b"gui-cli")
        return app

    def convert(_args, *, env, **_kwargs):
        logs = Path(env["HOME"]) / "Library/Application Support/docwen/logs"
        logs.mkdir()
        (logs / "mac-profile-proof.log").touch()
        output = tmp_path / "default.docx"
        document = Document()
        document.add_paragraph(macos_package.TOKEN)
        document.save(str(output))
        return SimpleNamespace(returncode=0, stdout=json.dumps({"data": {"output": str(output)}}), stderr="")

    monkeypatch.setattr(macos_package, "compose_app", compose)
    monkeypatch.setattr(macos_package, "subprocess", SimpleNamespace(run=convert))
    timer = Mock(SIGALRM=14)
    monkeypatch.setattr(macos_functional, "signal", timer)
    seen = []

    def smoke(binary, *, work_dir):
        kind = binary.read_text(encoding="ascii")
        seen.append(kind)
        asset = contract["artifacts"][len(seen) - 1]
        assert kind == asset["id"]
        installed = work_dir.parent / f"{kind}-extracted" / asset["root"]
        expected = installed / "DocWen.app/Contents/Resources/payload" if kind == "gui-cli" else installed
        assert binary == expected / "DocWenCLI"
        assert work_dir.name == f"{kind}-machine"
        assert (work_dir / "config_home").is_dir() and (work_dir / "log_home").is_dir()
        if fault == "protocol":
            raise RuntimeError("invalid machine terminal")
        if kind == "cli-only":
            if fault == "timeout":
                timer.signal.call_args.args[1](14, None)
            if fault == "payload":
                binary.write_bytes(b"changed")
            if fault == "archive":
                (work_dir.parent / contract["artifacts"][0]["name"]).write_bytes(b"changed")
        result = work_dir / "out.docx"
        if fault != "missing":
            result.write_bytes(binary.read_bytes())
        return result

    monkeypatch.setattr(verify_packaged_cli, "_run_machine_protocol_smoke", smoke)
    output = tmp_path / "published"
    report = tmp_path / "checks.json"
    failures = {
        "protocol": (RuntimeError, "invalid machine terminal"),
        "timeout": (TimeoutError, "session exceeded"),
        "missing": (ValueError, "missing local Machine output"),
        "payload": (PublicationError, "extracted payload identity mismatch"),
        "archive": (PublicationError, "candidate archive changed"),
    }
    if fault in failures:
        error, message = failures[fault]
        with pytest.raises(error, match=message):
            macos_package.package(tmp_path, output, report)
        assert not output.exists() and not report.exists()
    else:
        macos_package.package(tmp_path, output, report)
        assert seen == ["gui-cli", "cli-only"]
        packages = json.loads(report.read_bytes())["packages"]
        for kind in seen:
            record = packages[kind]
            assert record["machine"]["status"] == "passed"
            assert record["machine"]["document"]["sha256"] == hashlib.sha256(kind.encode()).hexdigest()
            assert record["sha256"] == hashlib.sha256((output / record["asset"]).read_bytes()).hexdigest()
    timer.alarm.assert_called_with(0)
    timer.signal.assert_called_with(14, timer.signal.return_value)
