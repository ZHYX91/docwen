"""Exercise macOS release checks with source CLI processes, never a substitute for package acceptance."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest
from scripts.release import macos_profile
from tests.support.subprocess_runner import run_subprocess

pytestmark = pytest.mark.integration


def test_mac_profile_upgrade_oracles_against_source_cli(tmp_path, monkeypatch):
    binary = tmp_path / "DocWenCLI"
    invocations = []

    def source_cli(argv, *, cwd, env, **kwargs):
        assert argv[0] == str(binary) and argv[1] == "convert"
        assert "DOCWEN_CONFIG_DIR" not in env and "DOCWEN_LOG_DIR" not in env
        assert Path(env["DOCWEN_DATA_DIR"]) == cwd / "trial"
        invocations.append((cwd.name, argv[4]))
        return run_subprocess(
            [sys.executable, "-B", "-m", "docwen_bundle.cli_entry", *argv[1:]],
            cwd=cwd,
            env={**env, "PYTHONPATH": os.pathsep.join(sys.path), "PYTHONUTF8": "1"},
            **kwargs,
        )

    monkeypatch.setenv("DOCWEN_CONFIG_DIR", str(tmp_path / "unrelated"))
    monkeypatch.setattr(macos_profile, "subprocess", SimpleNamespace(run=source_cli))
    report = macos_profile.run_profile_upgrade(binary, tmp_path / "profiles")
    assert macos_profile.profile_checks_passed(report)
    assert set(report["profiles"]) == {"0.9.0", "0.24.2"}
    assert not (tmp_path / "unrelated").exists()
    for tag, record in report["profiles"].items():
        assert [target for version, target in invocations if version == tag] == ["docx", "docx", "md"]
        assert record["manualRollback"] == "restored-original-bytes"
        assert record["futureVersionRejected"] and record["repeatLaunchStable"]
        assert record["source"]["bytes"] and record["docx"]["bytes"] and record["markdown"]["bytes"]

    report["profiles"]["0.9.0"]["repeatLaunchStable"] = False
    assert not macos_profile.profile_checks_passed(report)


def test_equal_byte_input_replacement_is_not_an_unchanged_original(tmp_path: Path, monkeypatch):
    source = tmp_path / "sample.md"
    source.write_bytes(b"original")

    def replace(*args, **kwargs):
        original = source.rename(tmp_path / "original.md")
        source.write_bytes(original.read_bytes())
        return SimpleNamespace(returncode=0, stdout="{}")

    monkeypatch.setattr(macos_profile, "subprocess", SimpleNamespace(run=replace))
    with pytest.raises(ValueError, match="changed its input"):
        macos_profile._run(tmp_path / "DocWenCLI", tmp_path, source, "docx", "upgraded")
