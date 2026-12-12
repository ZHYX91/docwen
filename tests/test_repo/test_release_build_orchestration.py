"""Build and workflow orchestration contracts around packaged verifiers."""

from __future__ import annotations

import ast
import sys
from pathlib import Path

import pytest
import yaml
from tests.support.release_packaging import (
    use_compact_pymupdf_layout_manifest,
    write_packaged_common_resources,
    write_packaged_gui_assets,
)
from tests.support.subprocess_runner import run_subprocess

pytestmark = pytest.mark.unit


@pytest.fixture(autouse=True)
def _use_compact_manifest(monkeypatch: pytest.MonkeyPatch) -> None:
    use_compact_pymupdf_layout_manifest(monkeypatch)


class _FakeBuildLogger:
    def __init__(self) -> None:
        self.errors: list[str] = []
        self.infos: list[str] = []

    def debug(self, _message: str) -> None:
        pass

    def error(self, message: str) -> None:
        self.errors.append(message)

    def end_step(self) -> None:
        pass

    def info(self, message: str) -> None:
        self.infos.append(message)

    def print_summary(self) -> None:
        pass

    def start_step(self, _message: str) -> None:
        pass

    def warning(self, _message: str) -> None:
        pass


def _write_build_required_docs(deploy_dir: Path) -> None:
    (deploy_dir / "README.md").write_text("readme", encoding="utf-8")
    (deploy_dir / "LICENSE").write_text("license", encoding="utf-8")


@pytest.mark.slow
def test_packaged_verifiers_remain_directly_executable() -> None:
    for script_path, expected_options in (
        ("scripts/release/verify_packaged_cli.py", ("--binary-dir", "--ocr-smoke")),
        ("scripts/release/verify_packaged_gui.py", ("--binary-dir",)),
    ):
        proc = run_subprocess(
            [sys.executable, script_path, "--help"],
            timeout=60,
        )
        assert proc.returncode == 0, proc.stderr
        assert all(option in proc.stdout for option in expected_options)


def test_build_verify_uses_packaged_resource_preflight(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from scripts.build import build

    deploy_dir = tmp_path / "deploy"
    deploy_dir.mkdir()
    write_packaged_common_resources(deploy_dir)
    _write_build_required_docs(deploy_dir)
    fake_logger = _FakeBuildLogger()
    monkeypatch.setattr(build, "logger", fake_logger)

    assert build.verify_build(deploy_dir, with_cli=False, with_gui=False) is True


def test_build_verify_fails_when_packaged_config_file_is_missing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from scripts.build import build

    deploy_dir = tmp_path / "deploy"
    deploy_dir.mkdir()
    write_packaged_common_resources(deploy_dir)
    _write_build_required_docs(deploy_dir)
    (deploy_dir / "configs" / "numbering" / "add.toml").unlink()
    fake_logger = _FakeBuildLogger()
    monkeypatch.setattr(build, "logger", fake_logger)

    assert build.verify_build(deploy_dir, with_cli=False, with_gui=False) is False
    assert any("build_configs_missing" in message for message in fake_logger.errors)


def test_build_verify_forces_packaged_settings_archive_and_frozen_smoke(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from scripts.build import build
    from scripts.release import verify_packaged_gui

    deploy_dir = tmp_path / "dist"
    deploy_dir.mkdir()
    write_packaged_common_resources(deploy_dir)
    write_packaged_gui_assets(deploy_dir)
    _write_build_required_docs(deploy_dir)
    (deploy_dir / build.EXE_NAME).write_bytes(b"placeholder")
    calls: list[list[str]] = []
    monkeypatch.setattr(verify_packaged_gui, "main", lambda args: calls.append(list(args)) or 0)
    monkeypatch.setattr(build, "logger", _FakeBuildLogger())

    assert build.verify_build(deploy_dir, with_cli=False, with_gui=True) is True
    assert calls == [
        [
            "--binary-dir",
            str(deploy_dir),
            "--binary-name",
            build.EXE_NAME,
            "--settings-smoke",
        ]
    ]


def _release_workflow() -> dict[str, object]:
    value = yaml.load(
        Path(".github/workflows/release.yml").read_text(encoding="utf-8"),
        Loader=yaml.BaseLoader,
    )
    assert isinstance(value, dict)
    return value


def _commands(job: dict[str, object]) -> str:
    steps = job["steps"]
    assert isinstance(steps, list)
    return "\n".join(str(step.get("run", "")) for step in steps if isinstance(step, dict))


def test_windows_models_are_primed_before_offline_build() -> None:
    jobs = _release_workflow()["jobs"]
    assert isinstance(jobs, dict)
    steps = jobs["build-windows"]["steps"]
    prime = next(step for step in steps if "--prime-models" in step.get("run", ""))
    build = next(step for step in steps if "build_production_candidate.py" in step.get("run", ""))
    assert steps.index(prime) < steps.index(build)
    assert "$env:RUNNER_TEMP/docwen-models" in prime["run"]
    env = build["env"]
    assert env["UV_OFFLINE"] == "1"
    root = "${{ runner.temp }}/docwen-models/rapidtable/"
    assert env["DOCWEN_TABLE_LAYOUT_MODEL"] == root + "layout_table.onnx"
    assert env["DOCWEN_RAPIDTABLE_MODEL"] == root + "slanet-plus.onnx"


def test_release_workflow_builds_each_supported_package_once_and_runs_packaged_gates() -> None:
    workflow = _release_workflow()
    jobs = workflow["jobs"]
    assert isinstance(jobs, dict)
    windows = jobs["build-windows"]
    linux = jobs["build-linux"]
    assert isinstance(windows, dict)
    assert isinstance(linux, dict)

    for job in (windows, linux, jobs["build-macos"]):
        assert "strategy" not in job
        expected_outputs = {"artifact_id": "${{ steps.upload.outputs.artifact-id }}"}
        if job is windows:
            expected_outputs["metadata_artifact_id"] = "${{ steps.windows-metadata.outputs.artifact-id }}"
        assert job["outputs"] == expected_outputs

    downloads = [step for step in jobs["verify-release"]["steps"] if "download-artifact@" in step.get("uses", "")]
    assert [step["with"] for step in downloads] == [
        {
            "artifact-ids": "${{ needs.build-windows.outputs.artifact_id }}",
            "path": "builds/windows",
            "digest-mismatch": "error",
        },
        {
            "artifact-ids": "${{ needs.build-linux.outputs.artifact_id }}",
            "path": "builds/linux",
            "digest-mismatch": "error",
        },
        {
            "artifact-ids": "${{ needs.build-macos.outputs.artifact_id }}",
            "path": "builds/macos",
            "digest-mismatch": "error",
        },
        {
            "artifact-ids": "${{ needs.build-windows.outputs.metadata_artifact_id }}",
            "path": "builds/windows",
            "digest-mismatch": "error",
        },
        {
            "artifact-ids": "${{ needs.build-client.outputs.artifact_id }}",
            "path": "builds/client",
            "digest-mismatch": "error",
        },
    ]

    windows_commands = _commands(windows)
    assert "scripts/release/build_production_candidate.py" in windows_commands
    assert "scripts/release/windows_candidate.py" in windows_commands
    assert '"--directory", $output' in windows_commands
    assert "$output/payload" not in windows_commands
    assert 'if ($env:PACKAGE_ONLY -eq "true") { $smokeArguments += "--smoke-only" }' in windows_commands
    attestation = next(
        step for step in windows["steps"] if step.get("name") == "Attest Windows package and producer metadata"
    )
    assert attestation["with"] == {"subject-checksums": "${{ runner.temp }}/docwen-candidate/windows-subjects.sha256"}
    assert "build_msix.py" not in windows_commands
    assert windows_commands.count("if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }") == 2
    assert '$env:PYTHONUTF8 = "1"' in windows_commands
    assert '$env:PYTHONIOENCODING = "utf-8"' in windows_commands

    linux_commands = _commands(linux)
    assert linux_commands.count("scripts/release/linux_archive.py") == 2
    assert "--proofread-report-smoke" in linux_commands
    assert "verify_packaged_gui.py" in linux_commands
    assert "--settings-smoke" in linux_commands
    assert linux_commands.count("--gongwen-fields-smoke") == 2
    linux_dependency_step = next(
        step for step in linux["steps"] if step.get("name") == "Install Linux GUI dependencies"
    )
    assert linux_dependency_step["run"] == "bash scripts/release/install_linux_build_dependencies.sh"
    container = linux["container"]
    assert isinstance(container, dict)
    image = container["image"]
    assert isinstance(image, str)
    assert image.startswith("mcr.microsoft.com/devcontainers/base:noble@sha256:")
    assert len(image.rsplit(":", 1)[1]) == 64
    dependencies = Path("scripts/release/install_linux_build_dependencies.sh").read_text(encoding="utf-8")
    assert "https://snapshot.ubuntu.com/ubuntu/" in dependencies
    assert "Dir::Etc::sourceparts=-" in dependencies
    assert "libegl1" in dependencies
    assert "fetch_with_retry indexes 5m -o 'APT::Update::Error-Mode=any' update" in dependencies
    assert "Acquire::Retries=3" in dependencies
    assert "fetch_with_retry archives 12m --download-only install" in dependencies
    assert "--kill-after=15s 15m" in dependencies
    assert "gpgv --keyring /usr/share/keyrings/ubuntu-archive-keyring.gpg" in dependencies
    assert "Dir::Cache::archives=$work/plan-archives" in dependencies
    assert "'Acquire::ForceHash=SHA256' --print-uris --download-only install" in dependencies
    assert 'apt-get "${apt_options[@]}" --no-download install' in dependencies
    cache_restore = next(step for step in linux["steps"] if step.get("id") == "apt-cache")
    cache_save = next(step for step in linux["steps"] if step.get("name") == "Save signed Ubuntu dependency cache")
    assert cache_restore["uses"].startswith("actions/cache/restore@")
    assert cache_save["uses"].startswith("actions/cache/save@")
    assert cache_restore["continue-on-error"] == cache_save["continue-on-error"] == "true"
    cache_path = linux_dependency_step["env"]["DOCWEN_RELEASE_APT_CACHE_DIR"]
    assert cache_path == "${{ runner.temp }}/docwen-release-apt"
    assert cache_save["with"]["path"] == cache_restore["with"]["path"] == cache_path
    cache_key = cache_restore["with"]["key"]
    assert cache_key.startswith("docwen-release-apt-v2-")
    assert image.rsplit(":", 1)[1] in cache_key
    assert "runner.arch" in cache_key
    assert (
        "hashFiles('scripts/release/install_linux_build_dependencies.sh', 'scripts/release/fetch_linux_archives.py')"
        in cache_key
    )
    assert "github.sha" not in cache_key
    assert cache_save["with"]["key"] == "${{ steps.apt-cache.outputs.cache-primary-key }}"
    assert "--windows-manifest builds/windows/windows-candidate.json" in _commands(jobs["verify-release"])

    for job_name, job in jobs.items():
        assert isinstance(job, dict), job_name
        environment = job.get("env", {})
        assert isinstance(environment, dict), job_name
        assert all("${{ runner." not in str(value) for value in environment.values()), job_name


def test_release_workflow_connects_tag_build_publication_and_independent_readback() -> None:
    workflow = _release_workflow()
    jobs = workflow["jobs"]
    assert isinstance(jobs, dict)
    verify, publish, post = jobs["verify-release"], jobs["publish"], jobs["post-verify"]
    assert workflow["concurrency"] == {"group": "release-${{ github.repository }}", "cancel-in-progress": "false"}
    assert jobs["source-checks"]["uses"] == "./.github/workflows/tests.yml"
    assert "needs.identity.outputs.build == 'true' && !inputs.macos_only" in jobs["source-checks"]["if"]
    assert "needs.identity.outputs.reused_source_checks != 'true'" in jobs["source-checks"]["if"]
    assert jobs["source-checks"]["needs"] == "identity"
    assert jobs["build-windows"]["needs"] == ["identity", "source-checks"]
    assert set(workflow["on"]) == {"workflow_dispatch"}
    assert publish["env"]["RELEASE_VERSION"] == "${{ needs.identity.outputs.version }}"
    assert "publication_entry.py" in _commands(jobs["identity"])
    reuse = next(step for step in jobs["identity"]["steps"] if step.get("id") == "reuse")
    assert "github.event_name == 'workflow_dispatch' && inputs.operation == 'verify'" in reuse["if"]
    assert "needs.identity.outputs.reused_source_checks != 'true'" in verify["if"]
    for platform in ("windows", "linux", "macos"):
        builder = jobs[f"build-{platform}"]
        assert (
            "needs.source-checks.result == 'skipped' && needs.identity.outputs.reused_source_checks == 'true'"
            in builder["if"]
        )
        upload = next(step for step in builder["steps"] if step.get("id") == "upload")
        assert f"'docwen-package-only-{platform}'" in upload["with"]["name"]
    metadata = next(step for step in jobs["build-windows"]["steps"] if step.get("id") == "windows-metadata")
    assert metadata["if"] == "needs.identity.outputs.reused_source_checks != 'true'"
    assert "needs.identity.outputs.publish == 'true'" in publish["if"]
    assert "needs.identity.outputs.verify_hosted == 'true'" in post["if"]
    assert "needs.verify-release" not in str(publish)
    assert "github.event_name == 'workflow_dispatch' && inputs.artifact_id != ''" in publish["if"]
    assert publish["environment"] == "release"
    assert publish["needs"] == "identity"
    assert publish["env"]["ARTIFACT_ID"] == "${{ inputs.artifact_id }}"
    assert workflow["on"]["workflow_dispatch"]["inputs"]["operation"]["options"] == ["verify", "publish"]
    assert set(workflow["on"]["workflow_dispatch"]["inputs"]) == {
        "operation",
        "artifact_id",
        "resume_artifact_id",
        "artifact_digest",
        "acceptance_artifact_id",
        "acceptance_artifact_digest",
        "resume_artifact_digest",
        "macos_only",
        "prior_source_run_id",
    }
    client = jobs["build-client"]
    assert client["name"] == "Build TypeScript client"
    assert _commands(client).count("npm pack ") == 1
    assert "verify_client_archive" in _commands(client)
    assert '--client-artifact-id "$CLIENT_ID"' in _commands(verify)
    assert '--acceptance-artifact-digest "$ACCEPTANCE_DIGEST"' in _commands(publish)
    assert '--resume-artifact-digest "$RESUME_DIGEST"' in _commands(publish)
    assert _commands(post).count('--artifact-digest "$ARTIFACT_DIGEST"') == 2
    assert _commands(publish).count('--artifact-digest "$ARTIFACT_DIGEST"') == 3
    assert _commands(publish).count('test "$GITHUB_RUN_ATTEMPT" -eq 1') == 2
    assert "--prepare-only" in _commands(publish) and '--claim-id "$CLAIM_ID"' in _commands(publish)
    claim = next(step for step in publish["steps"] if step.get("id") == "claim")
    assert "inputs.resume_artifact_id" in claim["with"]["name"]
    assert claim["with"]["if-no-files-found"] == "error"
    steps = publish["steps"]
    assert (
        'ln "$RUNNER_TEMP/prepared.json" "$RUNNER_TEMP/publication-progress.json"'
        in steps[steps.index(claim) - 1]["run"]
    )
    assert '--prepared "$RUNNER_TEMP/prepared.json"' in steps[steps.index(claim) + 1]["run"]
    assert steps[steps.index(claim) + 2]["if"] == "always() && steps.claim.outcome == 'success'"
    assert "publication.py assemble" in _commands(verify)
    assert "publication.py fetch" in _commands(publish)
    assert "publication.py publish" in _commands(publish)
    assert "resolve_publication" not in _commands(publish)
    assert not Path("scripts/release/resolve_publication.py").exists()
    assert "DOCWEN_IMMUTABILITY_READ_TOKEN" not in str(publish)
    assert '--artifact-id "$ARTIFACT_ID"' in _commands(publish)
    assert '--commit "$GITHUB_SHA"' in _commands(publish)
    assert "publication.py verify" in _commands(post)
    assert post["env"]["OPERATION"] == "${{ inputs.operation }}"
    assert post["env"]["ACCEPTANCE_ID"] == "${{ inputs.acceptance_artifact_id }}"
    assert post["env"]["ACCEPTANCE_DIGEST"] == "${{ inputs.acceptance_artifact_digest }}"
    assert 'if [[ "$OPERATION" == publish ]]' in _commands(post)
    assert '--acceptance-artifact-id "$ACCEPTANCE_ID" --acceptance-artifact-digest "$ACCEPTANCE_DIGEST"' in _commands(
        post
    )
    assert '"${acceptance_args[@]}"' in _commands(post)
    assert publish["outputs"]["publication_binding"] == "${{ steps.publish_release.outputs.publication_binding }}"
    assert post["env"]["PUBLICATION_BINDING"] == "${{ needs.publish.outputs.publication_binding }}"
    assert '--publication-binding "$PUBLICATION_BINDING"' in _commands(post)
    assert post["permissions"]["contents"] == "read"
    assert publish["permissions"]["contents"] == "write"
    assert verify["permissions"]["attestations"] == "write"
    assert verify["permissions"]["id-token"] == "write"
    assert "--clobber" not in _commands(publish)
    candidate_upload = next(step for step in verify["steps"] if step.get("id") == "publication")
    assert "if" not in candidate_upload
    assert int(candidate_upload["with"]["retention-days"]) >= 30
    metadata_upload = next(
        step for step in verify["steps"] if step.get("name") == "Upload small manifest for selected-platform acceptance"
    )
    assert (
        metadata_upload["with"]["name"] == "docwen-publication-metadata-${{ github.run_id }}-${{ github.run_attempt }}"
    )
    assert set(metadata_upload["with"]["path"].split()) == {"publication/candidate.json", "publication/SHA256SUMS.txt"}
    assert metadata_upload["with"]["overwrite"] == "false"
    assert metadata_upload["with"]["if-no-files-found"] == "error"
    assert int(metadata_upload["with"]["retention-days"]) >= 30
    assert verify["steps"].index(metadata_upload) > verify["steps"].index(candidate_upload)
    for job in jobs.values():
        for step in job.get("steps", []):
            if "uses" in step:
                action = step["uses"]
                assert action.rsplit("@", 1)[1].isalnum()
                assert len(action.rsplit("@", 1)[1]) == 40


@pytest.mark.parametrize(
    ("file", "platform", "root", "suffix"),
    [("msix", "msix", "${{ runner.temp }}/msix-output", "msix"), ("release", "macos", "build", "tar.gz")],
)
def test_failed_publications_preserve_only_diagnostic_inputs(file: str, platform: str, root: str, suffix: str) -> None:
    workflow = yaml.load(Path(f".github/workflows/{file}.yml").read_text(encoding="utf-8"), Loader=yaml.BaseLoader)
    [step] = [
        step
        for job in workflow["jobs"].values()
        for step in job.get("steps", [])
        if step.get("with", {}).get("name", "").startswith(f"failed-{platform}-publication-")
    ]
    assert step["if"] == "failure()"
    assert step["uses"].startswith("actions/upload-artifact@")
    options = step["with"]
    assert options["include-hidden-files"] == "true"
    assert options["overwrite"] == "false"
    folder = f"{root}/.docwen-{platform}-publish-*/"
    assert options["path"].splitlines() == [folder + "publication.json", folder + "*." + suffix]


def test_release_workflow_publishes_supported_windows_and_ubuntu_assets() -> None:
    workflow = Path(".github/workflows/release.yml").read_text(encoding="utf-8")
    packaging = Path("docs/packaging.md").read_text(encoding="utf-8")
    readme = Path("README.md").read_text(encoding="utf-8")
    project_metadata = Path("pyproject.toml").read_text(encoding="utf-8")
    assert "DocWenCLI-windows-x64.zip" not in workflow
    assert "DocWen-windows-x64.zip" in workflow
    assert "msix" not in workflow.lower()
    msix = Path(".github/workflows/msix.yml").read_text(encoding="utf-8")
    assert "DocWen-windows-x64.msix" in msix
    assert "docwen-microsoft-store-${{ github.run_id }}-${{ github.run_attempt }}" in msix
    assert "--portable-zip" in msix and "publication.py fetch-platform" in msix
    assert "--platform windows" in msix and "--receipt" in msix
    assert "build_production_candidate" not in msix
    assert '--commit "${{ steps.identity.outputs.portable_commit }}"' in msix
    assert '--packaging-commit "$env:GITHUB_SHA"' in msix
    assert "^[0-9a-f]{40}$" in msix
    assert "DocWenCLI-${RELEASE_VERSION}-linux-x64.tar.gz" in workflow
    assert "DocWen-${RELEASE_VERSION}-linux-x64.tar.gz" in workflow
    macos = _release_workflow()["jobs"]["build-macos"]
    macos_commands = _commands(macos)
    assert macos["runs-on"] == "macos-15"
    assert macos["env"]["MACOSX_DEPLOYMENT_TARGET"] == "14.0"
    assert macos["needs"] == ["identity", "source-checks", "macos-source-checks"]
    assert "needs.macos-source-checks.result == 'success'" in macos["if"]
    assert "needs.source-checks.result == 'success'" in macos["if"]
    targeted = _release_workflow()["jobs"]["macos-source-checks"]
    assert targeted["runs-on"] == "macos-15" and "tools/qa.py --suite platform" in _commands(targeted)
    assert "--tests-only" not in _commands(targeted) and "--skip" not in _commands(targeted)
    assert macos_commands.count("scripts/build/build.py") == 1
    assert "scripts/release/macos_package.py" in macos_commands
    assert "notarytool" not in macos_commands and "codesign-identity" not in macos_commands
    assert "build-macos" in _release_workflow()["jobs"]["verify-release"]["needs"]
    assert "DocWen packages one Windows x64 package and two Ubuntu 24.04 x64 packages" in packaging
    assert "DocWen 的发布目标为" in packaging
    download_section = readme.split("### Download and run\n", 1)[1].split("\n### ", 1)[0]
    assert all(target in download_section for target in ("Windows x64", "Ubuntu 24.04 x64", "Apple Silicon macOS 14+"))
    assert "Ubuntu and macOS also have separate CLI-only archives" in download_section
    assert "Release assets vary by version" in download_section
    assert "Older releases may not include macOS packages" in download_section
    assert '"Operating System :: Microsoft :: Windows"' in project_metadata
    assert '"Operating System :: POSIX :: Linux"' in project_metadata
    assert '"Operating System :: MacOS :: MacOS X"' in project_metadata


@pytest.mark.parametrize(
    ("blocked_job", "result", "macos_only", "build", "cancelled", "reused", "expected"),
    [
        (None, "success", False, True, False, False, True),
        (None, "success", True, True, False, False, False),
        (None, "success", False, False, False, False, False),
        (None, "success", False, True, True, False, False),
        (None, "success", False, True, False, True, False),
        *[
            (job, state, False, True, False, False, False)
            for job in ("identity", "build-windows", "build-linux", "build-macos", "build-client")
            for state in ("failure", "cancelled", "skipped")
        ],
    ],
)
def test_release_assembly_handles_optional_ancestor_skip_without_accepting_failed_producers(
    blocked_job: str | None,
    result: str,
    macos_only: bool,
    build: bool,
    cancelled: bool,
    reused: bool,
    expected: bool,
) -> None:
    """Evaluate the configured conjunction, with the unused Mac-only ancestor skipped.

    This is a bounded predicate check, not a GitHub runner emulator. The hosted
    ordinary release must also actually reach assembly before it is accepted.
    """
    job = _release_workflow()["jobs"]["verify-release"]
    expression = job.get("if", "")
    # GitHub otherwise inserts success(), which propagates the optional ancestor
    # skip even when all direct package producers completed successfully.
    assert "always()" in expression
    bindings = {
        "always()": True,
        "cancelled()": cancelled,
        "inputs.macos_only": macos_only,
        "needs.identity.outputs.build == 'true'": build,
        "needs.identity.outputs.reused_source_checks != 'true'": not reused,
        **{f"needs.{name}.result == 'success'": name != blocked_job or result == "success" for name in job["needs"]},
    }
    for atom in sorted(bindings, key=len, reverse=True):
        expression = expression.replace(atom, str(bindings[atom]))
    expression = expression.replace("&&", " and ").replace("!", " not ").strip()

    def evaluate(node: ast.AST) -> bool:
        if isinstance(node, ast.Expression):
            return evaluate(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, bool):
            return node.value
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, ast.Not):
            return not evaluate(node.operand)
        if isinstance(node, ast.BoolOp) and isinstance(node.op, ast.And):
            return all(evaluate(value) for value in node.values)
        raise AssertionError(f"Unrecognized release predicate: {ast.dump(node)}")

    assert evaluate(ast.parse(expression, mode="eval")) is expected


def test_build_main_exits_when_verification_fails(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from scripts.build import build

    deploy_dir = tmp_path / "deploy"
    deploy_dir.mkdir()
    fake_logger = _FakeBuildLogger()

    def fake_init_logger() -> _FakeBuildLogger:
        build.logger = fake_logger
        return fake_logger

    monkeypatch.setattr(build, "init_logger", fake_init_logger)
    monkeypatch.setattr(build, "build_app", lambda **_kwargs: ("0.0.0", deploy_dir))
    monkeypatch.setattr(build, "verify_build", lambda _deploy_dir, **_kwargs: False)
    monkeypatch.setattr(sys, "argv", ["build.py", "--cli-only"])

    with pytest.raises(SystemExit) as exc_info:
        build.main()

    assert exc_info.value.code == 1
    assert "构建验证失败!" in fake_logger.errors
    assert not any("构建成功完成" in message for message in fake_logger.infos)
