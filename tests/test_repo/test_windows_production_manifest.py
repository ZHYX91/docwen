from __future__ import annotations

import argparse
import hashlib
import json
import os
import subprocess
import zipfile
from copy import deepcopy
from pathlib import Path

import pytest
from scripts.release import build_production_candidate as production
from scripts.release import v4_package_input_build as v4_build
from scripts.release.publication_contract import CHECKSUM_NAME, release_asset_names

from docwen_core.version import PRODUCT_VERSION

pytestmark = pytest.mark.contract

ROOT = Path(__file__).resolve().parents[2]
MANIFEST = ROOT / "release" / "windows-production-manifest.v1.json"


def test_windows_production_manifest_has_one_offline_asset_and_fixed_epoch() -> None:
    manifest = production.read_manifest(MANIFEST)
    assert manifest["product"]["version"] == PRODUCT_VERSION
    assert manifest["product"]["releaseTagFormat"] == "{version}"
    assert manifest["product"]["cliJsonProtocolVersion"] == 3
    assert manifest["build"]["mode"] == "pure-python"
    assert manifest["build"]["reproducibilityEpoch"] == 1704067200
    assert manifest["channels"]["offlineZip"]["timestamp"] == "fixed-reproducibility-epoch"
    assert manifest["channels"]["offlineZip"]["assetName"] == "DocWen-windows-x64.zip"
    assert "DocWenCLI-windows-x64.zip" not in json.dumps(manifest)
    client = json.loads((ROOT / "packages/machine-client-ts/package.json").read_bytes())
    assert manifest["releaseAssetAllowlist"] == [
        *release_asset_names(PRODUCT_VERSION, client["version"]),
        CHECKSUM_NAME,
    ]
    assert manifest["toolchain"]["python"] == {
        "implementation": "CPython",
        "fullVersion": "3.12.13",
        "arch": "x86_64",
        "baseExecutableSha256": "02c3bcf63782cc34665ff39ea73d029128ef0849c5a67fe4bbb03748a63fb4f1",
    }
    assert manifest["payload"]["rootExecutables"] == ["DocWen.exe", "DocWenCLI.exe"]


def test_source_contracts_are_current() -> None:
    manifest = production.read_manifest(MANIFEST)
    hashes = production.verify_source_contracts(ROOT, manifest)
    for name in production.CLIENT_INPUTS[:2]:
        assert hashes[name] == hashlib.sha256((ROOT / name).read_bytes()).hexdigest()


@pytest.mark.parametrize("name", production.CLIENT_INPUTS[:2])
def test_changed_client_inputs_block_windows_production(monkeypatch, name):
    original = production.file_identity

    def drift(path):
        if path == ROOT / name:
            return {"sha256": "0" * 64}
        return original(path)

    monkeypatch.setattr(production, "file_identity", drift)
    with pytest.raises(production.ProductionBuildError, match="source_contract_hash_mismatch"):
        production.verify_source_contracts(ROOT, production.read_manifest(MANIFEST))


@pytest.mark.parametrize("replacement", [None, "zhyx91-docwen-machine-client-9.9.9.tgz", "DocWenCLI-windows-x64.zip"])
def test_windows_release_policy_rejects_missing_or_wrong_client(replacement):
    manifest = production.read_manifest(MANIFEST)
    names = manifest["releaseAssetAllowlist"]
    if replacement is None:
        names.pop(-2)
    else:
        names[-2] = replacement
    with pytest.raises(production.ProductionBuildError, match="release_asset_allowlist_drift"):
        production.verify_source_contracts(ROOT, manifest)


def test_toolchain_hashes_the_base_interpreter_not_the_path_bound_venv_launcher(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    launcher = tmp_path / "venv-python.exe"
    base = tmp_path / "python.exe"
    uv = tmp_path / "uv.exe"
    launcher.write_bytes(b"path-bound virtual environment launcher")
    base.write_bytes(b"stable managed CPython base executable")
    uv.write_bytes(b"pinned uv executable")
    manifest = {
        "toolchain": {
            "python": {
                "implementation": "CPython",
                "fullVersion": "3.12.13",
                "arch": "x86_64",
                "baseExecutableSha256": production.sha256_file(base),
            },
            "uv": {
                "version": "0.12.0",
                "build": "b88d7c5c4",
                "binarySha256": production.sha256_file(uv),
            },
            "pyinstallerVersion": "6.16.0",
        }
    }

    def fake_run(command: list[str], *, cwd: Path, env: dict[str, str] | None = None) -> str:
        del cwd, env
        if command[0] == str(launcher):
            return json.dumps(
                {
                    "implementation": "CPython",
                    "version": "3.12.13",
                    "arch": "AMD64",
                    "executable": str(launcher),
                    "baseExecutable": str(base),
                }
            )
        if command[0] == str(uv):
            return "uv 0.12.0 (b88d7c5c4 2026-07-28 x86_64-pc-windows-msvc)\n"
        raise AssertionError(command)

    monkeypatch.setattr(production, "run", fake_run)
    monkeypatch.setattr(production.importlib.metadata, "version", lambda name: "6.16.0")

    assert production.verify_toolchain(manifest, launcher, uv) == {
        "pythonBaseExecutable": production.sha256_file(base),
        "uv": production.sha256_file(uv),
    }


def test_build_environment_is_bound_to_the_verified_base_interpreter(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    uv = tmp_path / "uv.exe"
    base = tmp_path / "python.exe"
    clone = tmp_path / "source"
    clone_python = clone / ".venv" / "Scripts" / "python.exe"
    uv.write_bytes(b"pinned uv")
    base.write_bytes(b"verified base python")
    clone_python.parent.mkdir(parents=True)
    clone_python.write_bytes(b"project environment launcher")
    commands: list[list[str]] = []

    def fake_run(command: list[str], *, cwd: Path, env: dict[str, str] | None = None) -> str:
        assert cwd == clone
        assert env == {"UV_OFFLINE": "1"}
        commands.append(command)
        if command[0] == str(clone_python):
            return f"{base}\n"
        return ""

    monkeypatch.setattr(production, "run", fake_run)
    monkeypatch.setattr(Path, "samefile", lambda self, other: self == other)

    assert production.sync_project_environment(uv, clone, base, {"UV_OFFLINE": "1"}) == clone_python
    assert commands[0] == [
        str(uv),
        "sync",
        "--python",
        str(base),
        "--frozen",
        "--offline",
        "--extra",
        "dev",
    ]


def test_windows_build_environment_excludes_incidental_host_tool_paths(tmp_path: Path) -> None:
    clone_python = tmp_path / "clone" / ".venv" / "Scripts" / "python.exe"
    base_python = tmp_path / "python" / "python.exe"
    system_root = tmp_path / "Windows"
    clone_python.parent.mkdir(parents=True)
    base_python.parent.mkdir(parents=True)
    (system_root / "System32").mkdir(parents=True)
    clone_python.write_bytes(b"launcher")
    base_python.write_bytes(b"base")
    env = {
        "SYSTEMROOT": str(system_root),
        "PATH": r"C:\Users\runner\Android\jdk\bin;C:\host-tools",
        "SOURCE_DATE_EPOCH": "1704067200",
    }

    sanitized = production.windows_build_environment(env, clone_python, base_python)

    assert sanitized["PATH"].split(";") == [
        str(clone_python.parent.resolve()),
        str(base_python.parent.resolve()),
        str((system_root / "System32").resolve()),
        str(system_root.resolve()),
    ]
    assert "Android" not in sanitized["PATH"]
    assert sanitized["SOURCE_DATE_EPOCH"] == "1704067200"


def test_v4_toolchain_hashes_the_same_base_interpreter(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    launcher = tmp_path / "venv-python.exe"
    base = tmp_path / "python.exe"
    uv = tmp_path / "uv.exe"
    lock = tmp_path / "uv.lock"
    launcher.write_bytes(b"another path-bound virtual environment launcher")
    base.write_bytes(b"the same stable managed CPython base executable")
    uv.write_bytes(b"the same pinned uv executable")
    lock.write_bytes(b"the exact lock file")
    subprocess.run(["git", "init", "-q"], cwd=tmp_path, check=True)
    subprocess.run(["git", "add", "uv.lock"], cwd=tmp_path, check=True)
    subprocess.run(
        [
            "git",
            "-c",
            "user.name=DocWen QA",
            "-c",
            "user.email=qa@example.invalid",
            "-c",
            "commit.gpgsign=false",
            "commit",
            "-qm",
            "lock the test source",
        ],
        cwd=tmp_path,
        check=True,
    )
    manifest = {
        "schemaVersion": 1,
        "manifestId": "docwen-windows-production",
        "product": {"version": "0.12.0"},
        "toolchain": {
            "python": {
                "implementation": "CPython",
                "fullVersion": "3.12.13",
                "arch": "x86_64",
                "baseExecutableSha256": production.sha256_file(base),
            },
            "uv": {
                "version": "0.12.0",
                "build": "b88d7c5c4",
                "binarySha256": production.sha256_file(uv),
            },
            "pyinstallerVersion": "6.16.0",
        },
    }

    def fake_require_command(command: list[str], *, cwd: Path, label: str) -> subprocess.CompletedProcess[bytes]:
        del cwd
        if label == "python_runtime_probe":
            stdout = json.dumps(
                {
                    "implementation": "CPython",
                    "version": "3.12.13",
                    "arch": "AMD64",
                    "executable": str(launcher),
                    "baseExecutable": str(base),
                }
            ).encode()
        elif label == "uv_version":
            stdout = b"uv 0.12.0 (b88d7c5c4 2026-07-28 x86_64-pc-windows-msvc)\n"
        else:
            raise AssertionError((command, label))
        return subprocess.CompletedProcess(command, 0, stdout=stdout, stderr=b"")

    monkeypatch.setattr(v4_build, "_toolchain_policy", lambda repo: manifest)
    monkeypatch.setattr(v4_build, "require_command", fake_require_command)

    _policy, identity = v4_build._verify_base_toolchain(tmp_path, launcher, uv)
    assert identity["python"]["sha256"] == production.sha256_file(base)
    lock.write_bytes(b"a lock different from the selected source")
    with pytest.raises(v4_build.V4PackageInputError, match="uv_lock_identity_mismatch"):
        v4_build._verify_base_toolchain(tmp_path, launcher, uv)


def test_machine_contract_files_pin_machine_and_markdown_evidence() -> None:
    manifest = production.read_manifest(MANIFEST)
    files = manifest["sourceContracts"]["machineContractFiles"]
    assert [item["path"] for item in files] == list(production.MACHINE_CONTRACT_PATHS)
    assert len(files) == 62
    assert all(production.sha256_lf_source_file(ROOT / item["path"]) == item["sha256"] for item in files)


def test_machine_contract_files_fail_closed_when_an_expected_trace_is_missing() -> None:
    manifest = deepcopy(production.read_manifest(MANIFEST))
    manifest["sourceContracts"]["machineContractFiles"].pop()
    with pytest.raises(production.ProductionBuildError, match="machine_contract_files_count"):
        production.verify_source_contracts(ROOT, manifest)


def test_machine_contract_files_fail_closed_when_a_hash_drifts() -> None:
    manifest = deepcopy(production.read_manifest(MANIFEST))
    target = manifest["sourceContracts"]["machineContractFiles"][2]
    target["sha256"] = "0" * 64
    with pytest.raises(production.ProductionBuildError, match="source_contract_hash_mismatch"):
        production.verify_source_contracts(ROOT, manifest)


def test_deterministic_zip_normalizes_order_time_and_modes(tmp_path: Path) -> None:
    payload = tmp_path / "payload"
    payload.mkdir()
    (payload / "DocWen.exe").write_bytes(b"gui")
    (payload / "DocWenCLI.exe").write_bytes(b"cli")
    rows = production.capture_payload(payload)
    first = tmp_path / "first.zip"
    second = tmp_path / "second.zip"
    production.deterministic_zip(payload, first, rows, 1_700_000_001)
    production.deterministic_zip(payload, second, rows, 1_700_000_001)
    assert hashlib.sha256(first.read_bytes()).digest() == hashlib.sha256(second.read_bytes()).digest()
    with zipfile.ZipFile(first) as archive:
        assert archive.namelist() == ["DocWen.exe", "DocWenCLI.exe"]
        assert archive.comment == b""
        assert all(info.extra == b"" for info in archive.infolist())


@pytest.mark.parametrize("changed", [b"GUI", b"gu", b"gui+"])
def test_deterministic_zip_rejects_drift_before_writing_entry(tmp_path: Path, changed: bytes) -> None:
    payload = tmp_path / "payload"
    payload.mkdir()
    executable = payload / "DocWen.exe"
    executable.write_bytes(b"gui")
    (payload / "DocWenCLI.exe").write_bytes(b"cli")
    rows = production.capture_payload(payload)
    executable.write_bytes(changed)
    destination = tmp_path / "changed.zip"
    with pytest.raises(production.ProductionBuildError, match=r"payload_changed_after_capture:DocWen\.exe"):
        production.deterministic_zip(payload, destination, rows, 1_700_000_001)
    with zipfile.ZipFile(destination) as archive:
        assert not archive.namelist()


def test_capture_payload_is_canonical_and_requires_both_entry_points(tmp_path: Path) -> None:
    payload = tmp_path / "payload"
    payload.mkdir()
    (payload / "DocWen.exe").write_bytes(b"gui")
    (payload / "DocWenCLI.exe").write_bytes(b"cli")
    rows = production.capture_payload(payload)
    assert [row["path"] for row in rows] == ["DocWen.exe", "DocWenCLI.exe"]
    assert all(row["executable"] is True for row in rows)


@pytest.mark.parametrize(
    "relative,error",
    [
        ("_internal/api-ms-win-core-console-l1-1-0.dll", "payload_host_api_set_forbidden"),
        ("_internal/ucrtbase.dll", "payload_host_ucrt_forbidden"),
    ],
)
def test_capture_payload_rejects_host_selected_windows_runtime(tmp_path: Path, relative: str, error: str) -> None:
    payload = tmp_path / "payload"
    (payload / "_internal").mkdir(parents=True)
    (payload / "DocWen.exe").write_bytes(b"gui")
    (payload / "DocWenCLI.exe").write_bytes(b"cli")
    (payload / relative).write_bytes(b"host-selected runtime")

    with pytest.raises(production.ProductionBuildError, match=error):
        production.capture_payload(payload)


def test_packaged_record_normalization_removes_only_external_rows(tmp_path: Path) -> None:
    payload = tmp_path / "payload"
    record = payload / "_internal" / "example-1.0.dist-info" / "RECORD"
    record.parent.mkdir(parents=True)
    record.write_text(
        "package.py,sha256=stable,1\n../../Scripts/example.exe,sha256=volatile,2\nexample-1.0.dist-info/RECORD,,\n",
        encoding="utf-8",
    )
    assert production.normalize_packaged_record_files(payload) == {
        "changedFiles": 1,
        "removedRows": 1,
    }
    assert record.read_text(encoding="utf-8") == ("package.py,sha256=stable,1\nexample-1.0.dist-info/RECORD,,\n")


def test_packaged_msvc_runtime_normalization_uses_locked_dependency_files(tmp_path: Path) -> None:
    payload = tmp_path / "payload"
    internal = payload / "_internal"
    dependency = tmp_path / "site-packages" / "pikepdf"
    internal.mkdir(parents=True)
    dependency.mkdir(parents=True)
    expected: dict[str, bytes] = {}
    for index, (source_name, target_name) in enumerate(production.PACKAGED_MSVC_RUNTIME_FILES):
        source_bytes = f"locked-runtime-{index}".encode()
        (dependency / source_name).write_bytes(source_bytes)
        (internal / target_name).write_bytes(f"host-runtime-{index}".encode())
        expected[target_name] = source_bytes

    result = production.normalize_packaged_msvc_runtime(payload, dependency)

    assert result["sourcePackage"] == "pikepdf"
    assert [item["path"] for item in result["files"]] == [
        f"_internal/{target_name}" for _source_name, target_name in production.PACKAGED_MSVC_RUNTIME_FILES
    ]
    assert all((internal / name).read_bytes() == contents for name, contents in expected.items())


def test_packaged_msvc_runtime_normalization_fails_before_partial_replacement(tmp_path: Path) -> None:
    payload = tmp_path / "payload"
    internal = payload / "_internal"
    dependency = tmp_path / "site-packages" / "pikepdf"
    internal.mkdir(parents=True)
    dependency.mkdir(parents=True)
    first_target: Path | None = None
    for index, (source_name, target_name) in enumerate(production.PACKAGED_MSVC_RUNTIME_FILES):
        target = internal / target_name
        target.write_bytes(f"host-runtime-{index}".encode())
        if first_target is None:
            first_target = target
        if index != len(production.PACKAGED_MSVC_RUNTIME_FILES) - 1:
            (dependency / source_name).write_bytes(f"locked-runtime-{index}".encode())

    assert first_target is not None
    original = first_target.read_bytes()
    missing_source = production.PACKAGED_MSVC_RUNTIME_FILES[-1][0]
    with pytest.raises(production.ProductionBuildError, match=f"packaged_msvc_runtime_source_missing:{missing_source}"):
        production.normalize_packaged_msvc_runtime(payload, dependency)

    assert first_target.read_bytes() == original


@pytest.fixture
def build_args(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> argparse.Namespace:
    repo = tmp_path.resolve() / "repo"
    repo.mkdir()
    manifest = repo / "manifest.json"
    manifest.write_bytes(MANIFEST.read_bytes())
    monkeypatch.setattr(production, "git", lambda repo, command, *args: "" if command == "status" else "1")
    monkeypatch.setattr(production, "verify_source_contracts", lambda *args, **kwargs: {})
    monkeypatch.setattr(production, "_verify_toolchain", lambda *_: ({}, repo))
    return argparse.Namespace(
        repo=repo,
        manifest=manifest,
        python=repo,
        uv=repo,
        work_root=repo.parent / "work",
        output_root=repo.parent / "output",
    )


@pytest.mark.parametrize("work,output", [("same", "same"), ("a", "a/b"), ("a/b", "a"), ("a", "p/../a")])
def test_production_rejects_overlapping_roots_before_creation(build_args, work, output):
    base = build_args.repo.parent
    build_args.work_root = base / work
    build_args.output_root = base / output
    with pytest.raises(production.ProductionBuildError, match="build_roots_overlap"):
        production.build(build_args)
    assert list(base.iterdir()) == [build_args.repo]


def test_production_rejects_aliased_parent_before_creation(build_args):
    base = build_args.repo.parent
    parent = base / "parent"
    parent.mkdir()
    alias = base / "alias"
    if os.name == "nt":
        import _winapi

        _winapi.CreateJunction(str(parent), str(alias))
    else:
        alias.symlink_to(parent, target_is_directory=True)
    build_args.work_root = parent / "work"
    build_args.output_root = alias / "work" / "output"
    with pytest.raises(production.ProductionBuildError, match="build_roots_overlap"):
        production.build(build_args)
    assert not list(parent.iterdir())


@pytest.mark.parametrize("existing", ["work", "output", "both"])
def test_preflight_collision_never_adopts_another_build(build_args, existing):
    captured = []
    if existing != "output":
        captured.append(production._BuildLease.create(build_args.work_root, kind="production-build-work"))
    if existing != "work":
        captured.append(production._BuildLease.create(build_args.output_root, kind="partial-production-output"))
    for lease in captured:
        (lease.root / "data").write_bytes(b"active")
    with pytest.raises(production.ProductionBuildError, match="root_already_exists"):
        production.build(build_args)
    for lease in captured:
        lease.verify()
        assert (lease.root / "data").read_bytes() == b"active"
    assert build_args.output_root.exists() == (existing != "work")
    assert build_args.work_root.exists() == (existing != "output")


@pytest.mark.parametrize("collision", ["work", "output"])
def test_production_collision_after_preflight_does_not_adopt_competing_lease(build_args, monkeypatch, collision):
    captured = []

    def race(*args):
        if collision == "work":
            owned = production._BuildLease.create(build_args.work_root, kind="production-build-work")
        else:
            owned = production._BuildLease.create(build_args.output_root, kind="partial-production-output")
        captured.append(owned)
        (owned.root / "data").write_bytes(b"active")
        monkeypatch.setattr(production._BuildLease, "create", lambda *a, **kw: pytest.fail("unexpected write"))
        return {}, build_args.repo

    monkeypatch.setattr(production, "_verify_toolchain", race)
    with pytest.raises(FileExistsError):
        production.build(build_args)
    captured[0].verify()
    assert (captured[0].root / "data").read_bytes() == b"active"
    assert build_args.output_root.exists() == (collision == "output")
    assert build_args.work_root.exists() == (collision == "work")


def test_failed_production_build_retains_work_as_failure_and_removes_partial_output(build_args, monkeypatch):
    work, output = build_args.work_root, build_args.output_root

    def fail_clone(*args, **kwargs):
        (work / "diagnostic.txt").write_text("failure")
        (output / "partial.bin").write_bytes(b"partial")
        raise production.ProductionBuildError("boom")

    monkeypatch.setattr(production, "run", fail_clone)
    with pytest.raises(production.ProductionBuildError, match="boom"):
        production.build(build_args)

    lease = json.loads((work / production.PRODUCTION_WORK_LEASE).read_bytes())
    assert lease["state"] == "retained-failure"
    assert lease["error"] == "ProductionBuildError:boom"
    assert (work / "diagnostic.txt").read_text() == "failure"
    assert not output.exists()


@pytest.mark.parametrize("replacement", ["root", "marker", "content"])
def test_failed_production_build_preserves_replaced_roots_and_leases(build_args, monkeypatch, replacement):
    records = {}

    def fail_clone(*args, **kwargs):
        for root, name in (
            (build_args.work_root, production.PRODUCTION_WORK_LEASE),
            (build_args.output_root, production.PRODUCTION_OUTPUT_LEASE),
        ):
            marker = root / name
            content = marker.read_bytes()
            if replacement == "root":
                root.rename(root.with_suffix(".original"))
                root.mkdir()
                # Move the exact lease along with its file identity to a different root.
                (root.with_suffix(".original") / name).rename(marker)
            elif replacement == "marker":
                marker.rename(root / "old")
                marker.write_bytes(content)
            else:
                marker.write_bytes(content + b" ")
            (root / "data").write_bytes(b"preserve")
            records[marker] = marker.read_bytes()
        raise production.ProductionBuildError("boom")

    monkeypatch.setattr(production, "run", fail_clone)
    with pytest.raises(production.ProductionBuildError, match="boom") as failure:
        production.build(build_args)
    assert any("production work lease finalization failed" in note for note in failure.value.__notes__)
    assert any("production output finalization failed" in note for note in failure.value.__notes__)
    recovery = json.loads(build_args.output_root.with_suffix(".recovery.json").read_bytes())
    assert recovery["knownOutcome"] == "retained-failure"
    assert recovery["executionError"]["message"] == "boom"
    for marker, content in records.items():
        assert marker.read_bytes() == content
        assert (marker.parent / "data").read_bytes() == b"preserve"


@pytest.mark.parametrize("interrupted", [False, True])
def test_incomplete_output_losing_marker_during_removal_records_original_identity(tmp_path, monkeypatch, interrupted):
    output = production._BuildLease.create(tmp_path.resolve() / "output", kind="partial-production-output")
    (output.root / "payload").mkdir()
    original = output.root.stat()

    def interrupt_removal(path):
        assert path == output.root
        output.marker.unlink()
        raise PermissionError("locked partial payload")

    monkeypatch.setattr(production.shutil, "rmtree", interrupt_removal)
    error = KeyboardInterrupt() if interrupted else production.ProductionBuildError("build failed")
    production._close_failed_build(production._BuildRoots(output=output), error)
    assert not output.marker.exists()
    assert (output.root / "payload").is_dir()
    record = json.loads(output.root.with_suffix(".recovery.json").read_bytes())
    assert record["rootIdentity"] == {"device": original.st_dev, "inode": original.st_ino}
    assert record["lease"] == output.lease
    assert record["knownOutcome"] == ("retained-interrupted" if interrupted else "retained-failure")
    assert record["executionError"]["type"] == type(error).__name__
    assert record["recordingError"]["message"] == "locked partial payload"


def test_retained_build_never_advertises_reclaimable_success(tmp_path, monkeypatch):
    work = production._BuildLease.create(tmp_path.resolve() / "kept", kind="production-build-work")
    save = production._BuildLease.save
    observed = []

    def record(lease, state):
        save(lease, state)
        observed.append(json.loads(lease.marker.read_bytes())["state"])

    monkeypatch.setattr(production._BuildLease, "save", record)
    work.finish_work(keep=True)
    assert observed == ["retained-manual"]
    work.verify()


def test_inventory_stops_on_unreadable_subtree(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    root = tmp_path / "payload"
    child = root / "assets"
    child.mkdir(parents=True)
    (root / "entry").write_bytes(b"entry")
    (child / "model").write_bytes(b"model")
    scan = os.scandir

    def denied(path):
        if Path(path) == child:
            raise PermissionError("cannot inventory assets")
        return scan(path)

    with monkeypatch.context() as patch:
        patch.setattr(os, "scandir", denied)
        with pytest.raises(PermissionError, match="cannot inventory assets"):
            production.capture_payload(root)
