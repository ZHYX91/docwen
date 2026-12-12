from __future__ import annotations

import hashlib
import json
import sys
import zipfile
from collections.abc import Sequence
from pathlib import Path

import pytest
from scripts.release import build_production_candidate as production
from scripts.release import windows_candidate
from scripts.release.publication_contract import PublicationError

pytestmark = pytest.mark.contract

ROOT = Path(__file__).resolve().parents[2]


@pytest.mark.parametrize(
    "gui_bytes,cleanup_failure",
    [
        (b"first source version", None),
        (b"changed source version", None),
        (b"completed payload", "marker-removed"),
        (b"completed payload", "marker-replaced"),
        (b"completed payload", "marker-intact"),
    ],
)
def test_candidate_records_one_build_without_precomputed_output_hashes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, gui_bytes: bytes, cleanup_failure: str | None
) -> None:
    repo = tmp_path / "repo"
    manifest_path = repo / "release" / "windows-production-manifest.v1.json"
    manifest_path.parent.mkdir(parents=True)
    manifest_path.write_bytes((ROOT / "release/windows-production-manifest.v1.json").read_bytes())
    manifest = production.read_manifest(manifest_path)
    assert "allowlist" not in manifest["payload"]
    work, output = tmp_path / "work", tmp_path / "output"
    python = Path(sys.executable).resolve()
    uv = tmp_path / "uv"
    uv.write_bytes(b"verified-toolchain-placeholder")
    lock_bytes = b"the lockfile tracked by the selected commit"
    lock_sha256 = hashlib.sha256(lock_bytes).hexdigest()
    build_calls: list[Sequence[str]] = []
    source_commit = "a" * 40
    source_notice = f"Download project source: https://github.com/ZHYX91/docwen/archive/{source_commit}.tar.gz\n"

    def fake_git(_repo: Path, *args: str) -> str:
        if args[0] == "status":
            return ""
        if args[0] == "show":
            return "1704067200"
        return "b" * 40 if args[-1] == "HEAD^{tree}" else source_commit

    def fake_run(command: Sequence[str], *, cwd: Path, env: dict[str, str] | None = None) -> str:
        if command[:2] == ["git", "clone"]:
            (work / "source").mkdir()
        elif command[:2] == ["git", "checkout"]:
            (cwd / "uv.lock").write_bytes(lock_bytes)
            (cwd / "README.md").write_text(
                "[日本語](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ja-JP.md)\n", encoding="utf-8"
            )
            guides = cwd / "docs" / "i18n"
            guides.mkdir(parents=True)
            (guides / "README.ja-JP.md").write_text(
                "[English](https://github.com/ZHYX91/docwen/blob/main/README.md)\n", encoding="utf-8"
            )
        else:
            assert command[1] == "scripts/build/build.py"
            assert command[command.index("--source-commit") + 1] == source_commit
            assert env is not None and env["UV_OFFLINE"] == "1"
            build_calls.append(command)
            deploy = cwd / "dist" / f"DocWen_v{manifest['product']['version']}_win-x64"
            deploy.mkdir(parents=True)
            (deploy / "DocWen.exe").write_bytes(gui_bytes)
            (deploy / "DocWenCLI.exe").write_bytes(b"cli")
            (deploy / "SOURCE_CODE.txt").write_text(source_notice, encoding="utf-8", newline="\n")
        return "primitive build completed"

    def fake_verify_source_contracts(_repo: Path, _manifest: object, *, commit: str) -> dict[str, str]:
        assert commit == source_commit
        return {"uv.lock": lock_sha256}

    monkeypatch.setattr(production, "git", fake_git)
    monkeypatch.setattr(production, "run", fake_run)
    monkeypatch.setattr(production, "verify_source_contracts", fake_verify_source_contracts)
    monkeypatch.setattr(production, "_verify_toolchain", lambda *_: ({"toolchain": "verified"}, python))
    monkeypatch.setattr(production, "sync_project_environment", lambda *_: python)
    monkeypatch.setattr(production, "windows_build_environment", lambda env, *_: env)
    monkeypatch.setattr(production, "normalize_packaged_msvc_runtime", lambda *_: {})
    args = production.parser().parse_args(
        [
            "--repo",
            str(repo),
            "--manifest",
            str(manifest_path),
            "--python",
            str(python),
            "--uv",
            str(uv),
            "--work-root",
            str(work),
            "--output-root",
            str(output),
        ]
    )

    if cleanup_failure is None:
        result = production.build(args)
        assert not work.exists()
        assert not (output / production.PRODUCTION_OUTPUT_LEASE).exists()
    else:
        marker = work / production.PRODUCTION_WORK_LEASE
        recovery = work.with_name("work.recovery.json")
        snapshots = {}

        def fail_cleanup(root):
            assert root == work.resolve()
            for path in output.rglob("*"):
                if path.is_file() and path.name != production.PRODUCTION_OUTPUT_LEASE:
                    snapshots[path] = path.read_bytes()
            if cleanup_failure != "marker-intact":
                marker.unlink()
            if cleanup_failure == "marker-replaced":
                marker.write_bytes(b"other owner")
            raise PermissionError("work file locked")

        monkeypatch.setattr(production.shutil, "rmtree", fail_cleanup)
        with pytest.raises(PermissionError, match="work file locked"):
            production.build(args)
        assert snapshots and all(path.read_bytes() == content for path, content in snapshots.items())
        retained = json.loads((output / production.PRODUCTION_OUTPUT_LEASE).read_bytes())
        assert retained["state"] == "retained-cleanup-failure"
        assert retained["outcome"] == "completed-success"
        assert "work file locked" in retained["error"]
        if cleanup_failure == "marker-intact":
            assert json.loads(marker.read_bytes())["state"] == "retained-cleanup-failure"
        else:
            evidence = json.loads(recovery.read_bytes())
            assert evidence["knownOutcome"] == "completed-success"
            assert evidence["rootIdentity"] == {"device": work.stat().st_dev, "inode": work.stat().st_ino}
            assert evidence["root"] == str(work.resolve())
            assert evidence["error"] == "work file locked"
            if cleanup_failure == "marker-replaced":
                assert marker.read_bytes() == b"other owner"
            else:
                assert not marker.exists()
        result = json.loads((output / "evidence" / "resolved-build-inputs.json").read_bytes())

    assert len(build_calls) == 1
    assert result["sourceContracts"]["uv.lock"] == lock_sha256
    payload_manifest_path = output / "evidence" / "payload-manifest.json"
    payload_manifest = json.loads(payload_manifest_path.read_bytes())
    assert payload_manifest["files"][0] == {
        "path": "DocWen.exe",
        "bytes": len(gui_bytes),
        "executable": True,
        "sha256": hashlib.sha256(gui_bytes).hexdigest(),
    }
    assert result["payloadManifestSha256"] == production.sha256_file(payload_manifest_path)
    archive = output / result["offlineZip"]["name"]
    assert result["offlineZip"]["sha256"] == production.sha256_file(archive)
    smoke_calls = []
    monkeypatch.setattr(windows_candidate.subprocess, "run", lambda command, **_: smoke_calls.append(command))
    options = {
        "repository": "ZHYX91/docwen",
        "commit": source_commit,
        "version": manifest["product"]["version"],
        "run_id": 1,
        "attempt": 1,
        "source_ref": "refs/heads/main",
    }
    if cleanup_failure is None:
        record = windows_candidate.create(output, **options)
        assert record["assets"][archive.name]["sha256"] == result["offlineZip"]["sha256"]
        assert len(smoke_calls) == 3
    else:
        with pytest.raises(PublicationError, match="Windows production evidence mismatch"):
            windows_candidate.create(output, **options)
        assert not smoke_calls
    with zipfile.ZipFile(archive) as packaged:
        assert packaged.namelist() == ["DocWen.exe", "DocWenCLI.exe", "README.ja-JP.md", "README.md", "SOURCE_CODE.txt"]
        assert packaged.read("README.md").decode("utf-8") == "[日本語](README.ja-JP.md)\n"
        assert packaged.read("README.ja-JP.md").decode("utf-8") == "[English](README.md)\n"
        assert packaged.read("DocWen.exe") == gui_bytes
        assert packaged.read("SOURCE_CODE.txt").decode("utf-8") == source_notice
