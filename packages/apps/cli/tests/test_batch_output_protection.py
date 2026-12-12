"""Overwrite consent never extends to sibling inputs or same-batch publications."""

from __future__ import annotations

import json
import threading
from pathlib import Path

import pytest
from openpyxl import Workbook

from docwen_bundle.runtime_factory import create_runtime_port
from docwen_cli import batch_execution
from docwen_cli.commands.execution_v3 import preflight_execution
from docwen_cli.execution_deadline import NoopDeadline
from docwen_cli.main import _build_parser, main
from docwen_core.models.artifact import ArtifactManifest
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest, OutputPolicy
from docwen_runtime.config import ConfigLoader
from docwen_runtime.output.finalizer import OutputFinalizer

pytestmark = pytest.mark.integration


@pytest.fixture
def batch_runtime(tmp_path, monkeypatch):
    # A runtime console handler would outlive pytest's per-test stderr stream.
    monkeypatch.setenv("DOCWEN_RUNTIME_ROOT", str(tmp_path / "runtime"))
    loader = ConfigLoader(
        user_dir=tmp_path / "config",
        runtime_overrides={"logger": {"console_enable": False, "enable": False}},
    )
    return create_runtime_port(config_loader=loader)


@pytest.mark.parametrize("duplicate", [False, True])
def test_batch_validate_rejects_conflicts_before_runtime(tmp_path, capsys, duplicate):
    other = tmp_path / "other"
    other.mkdir()
    source = tmp_path / ("a.md" if duplicate else "a.docx")
    sibling = other / "a.md" if duplicate else tmp_path / "a_checked.docx"
    source.write_bytes(b"source")
    sibling.write_bytes(b"sibling")
    args = _build_parser().parse_args(
        ["batch", "validate", str(source), str(sibling), "--report-dir", str(tmp_path), "--overwrite", "--json"]
    )
    assert preflight_execution(args) == 7
    assert json.loads(capsys.readouterr().out)["error"]["code"] == "output_collision"
    assert sibling.read_bytes() == b"sibling"
    assert not (tmp_path / "a_proofread_report.json").exists()


@pytest.mark.parametrize("jobs", [1, 2])
def test_real_sheet_names_collide_only_after_conversion(tmp_path, capsys, jobs, batch_runtime):
    sources = []
    for name, sheet in (("x", "y_z"), ("x_y", "z")):
        source = tmp_path / f"{name}.xlsx"
        workbook = Workbook()
        first = workbook.active
        assert first is not None
        first["A1"] = "visible"
        workbook.create_sheet(sheet)["A1"] = name
        workbook.save(source)
        sources.append(str(source))
    output = tmp_path / "outputs"
    output.mkdir()
    shared = output / "x_y_z.csv"
    shared.write_bytes(b"old")
    code = main(
        [
            "batch",
            "convert",
            *sources,
            "--to",
            "csv",
            "--output-dir",
            str(output),
            "--overwrite",
            "--jobs",
            str(jobs),
            "--json",
        ],
        runtime_port=batch_runtime,
    )
    data = json.loads(capsys.readouterr().out)
    assert code == 9, data
    results = data["data"]["results"]
    [winner] = [row for row in results if row["success"]]
    [loser] = [row for row in results if not row["success"]]
    assert shared.read_text(encoding="utf-8-sig").strip() == Path(winner["input"]).stem
    assert loser["error"]["details"] == "FINALIZER_PARTIAL"
    assert [len(row["artifacts"]) for row in (winner, loser)] == [2, 1]
    assert len({artifact["path"] for row in results for artifact in row["artifacts"]}) == 3


@pytest.mark.parametrize("stop", ["interrupt", "timeout"])
def test_unconfirmed_worker_cannot_overwrite_unscheduled_batch_input(tmp_path, monkeypatch, stop):
    source = tmp_path / "input.pdf"
    sibling = tmp_path / "input_page_02.png"
    source.write_bytes(b"input")
    sibling.write_bytes(b"original")
    alias = tmp_path / "alias.png"
    alias.hardlink_to(sibling)
    staged = tmp_path / "stage"
    staged.write_bytes(b"new")
    request = ConversionRequest(
        request_id="late",
        input_refs=[FileRef(str(source), "pdf", "layout", source.stat().st_size)],
        target_format="png",
        output_policy=OutputPolicy(output_dir=str(tmp_path), overwrite_mode="overwrite"),
    )
    started, release, finished = threading.Event(), threading.Event(), threading.Event()
    outcomes = []
    deadline = NoopDeadline()

    class LateWorker:
        def execute_single(self, actual):
            started.set()
            try:
                assert release.wait(5)
                result = OutputFinalizer().finalize(
                    task_id=actual.request_id,
                    artifacts=[
                        ArtifactManifest(name, "image", str(staged), name) for name in (sibling.name, alias.name)
                    ],
                    input_path=str(source),
                    policy=actual.output_policy,
                )
                outcomes.append(result)
                return result
            finally:
                finished.set()

    def stop_after_submit(*args, **kwargs):
        assert started.wait(5)
        if stop == "interrupt":
            raise KeyboardInterrupt
        deadline.timed_out = True
        return set(), set()

    monkeypatch.setattr(batch_execution, "wait", stop_after_submit)
    monkeypatch.setattr(batch_execution, "_CANCELLATION_WAIT_SECONDS", 0)
    try:
        batch = batch_execution.execute_batch_requests(
            LateWorker(),
            [(0, request)],
            batch_inputs=(str(source), str(sibling)),
            deadline=deadline,
            max_workers=1,
            stop_on_error=False,
        )
        assert batch.results[0].metrics.extra["execution_state"] == "cancellation_unconfirmed"
    finally:
        release.set()
        assert finished.wait(5)
    [outcome] = outcomes
    assert not outcome.success and not outcome.artifacts
    assert sum(d.code == "FINALIZER_PLACE_ERROR" for d in outcome.diagnostics) == 2
    assert alias.samefile(sibling) and sibling.read_bytes() == b"original"


def test_batch_validate_only_replaces_unrelated_reports(tmp_path, capsys, batch_runtime):
    source, sibling = tmp_path / "first.md", tmp_path / "second.md"
    source.write_bytes(b"# First")
    sibling.write_bytes(b"# Second")
    protected = tmp_path / "first_proofread_report.json"
    protected.hardlink_to(sibling)
    allowed = tmp_path / "second_proofread_report.json"
    allowed.write_bytes(b"old")
    code = main(
        [
            "batch",
            "validate",
            str(source),
            str(sibling),
            "--report-dir",
            str(tmp_path),
            "--overwrite",
            "--continue-on-error",
            "--json",
        ],
        runtime_port=batch_runtime,
    )
    payload = json.loads(capsys.readouterr().out)
    assert code == 9, payload
    failed, succeeded = payload["data"]["results"]
    assert not failed["success"] and failed["error"]["details"] == "FINALIZER_FAILED"
    assert protected.samefile(sibling) and sibling.read_bytes() == b"# Second"
    assert succeeded["success"] and Path(succeeded["output"]) == allowed
    assert "issues" in json.loads(allowed.read_text(encoding="utf-8"))


@pytest.mark.parametrize("jobs", [1, 2])
@pytest.mark.parametrize("extension", ["csv", "tsv"])
@pytest.mark.parametrize("missing", [False, True])
def test_sheet_exports_check_actual_names_instead_of_workbook_stems(
    tmp_path, capsys, jobs, extension, missing, batch_runtime
):
    output = tmp_path / "out"
    output.mkdir()
    unrelated = output / f"sample.{extension}"
    unrelated.write_bytes(b"preserve")
    inputs = []
    for name in ("first", "second"):
        folder = tmp_path / name
        folder.mkdir()
        source = folder / "sample.xlsx"
        book = Workbook()
        sheet = book.active
        assert sheet is not None
        sheet.title = name
        sheet["A1"] = name
        book.save(source)
        book.close()
        inputs.append(str(source))
    if missing:
        inputs.insert(0, str(tmp_path / f"sample.{extension}"))
    code = main(
        [
            "batch",
            "convert",
            *inputs,
            "--to",
            extension,
            "--output-dir",
            str(output),
            "--jobs",
            str(jobs),
            "--continue-on-error",
            "--json",
        ],
        runtime_port=batch_runtime,
    )
    payload = json.loads(capsys.readouterr().out)
    assert code == (9 if missing else 0), payload
    assert unrelated.read_bytes() == b"preserve"
    results = payload["data"]["results"]
    assert [item["input"] for item in results] == inputs
    if missing:
        assert results[0]["error"]["code"] == "invalid_input"
    for name, result in zip(("first", "second"), results[-2:], strict=True):
        target = output / f"sample_{name}.{extension}"
        assert result["success"] and Path(result["output"]) == target
        assert target.read_text(encoding="utf-8-sig").strip() == name


@pytest.mark.parametrize("overwrite", [False, True])
def test_same_sheet_name_cannot_replace_a_prior_batch_result(tmp_path, capsys, batch_runtime, overwrite):
    inputs = []
    for name in ("a", "b"):
        folder = tmp_path / name
        folder.mkdir()
        book = Workbook()
        sheet = book.active
        assert sheet is not None
        sheet.title = "data"
        sheet["A1"] = name
        source = folder / "sales.xlsx"
        book.save(source)
        book.close()
        inputs.append(str(source))
    output = tmp_path / "results"
    argv = ["batch", "convert", *inputs, "--to", "csv", "--output-dir", str(output), "--continue-on-error", "--json"]
    if overwrite:
        argv.append("--overwrite")
    code = main(argv, runtime_port=batch_runtime)
    payload = json.loads(capsys.readouterr().out)
    assert code == 9, payload
    first, second = payload["data"]["results"]
    assert first["success"] and not second["success"]
    assert (output / "sales_data.csv").read_text(encoding="utf-8-sig").strip() == "a"


@pytest.mark.parametrize("batch", [False, True])
def test_home_destination_is_shared_by_probe_and_real_delivery(tmp_path, monkeypatch, capsys, batch_runtime, batch):
    from docwen_cli.commands import execution_v3

    home = tmp_path / "home"
    home.mkdir()
    cwd = tmp_path / "work"
    cwd.mkdir()
    literal = cwd / "~"
    literal.mkdir()
    monkeypatch.chdir(cwd)
    for key in ("USERPROFILE", "HOME"):
        monkeypatch.setenv(key, str(home))

    probed = []
    original = execution_v3._directory_accepts_write_probe

    def probe(path):
        probed.append(path)
        return original(path)

    monkeypatch.setattr(execution_v3, "_directory_accepts_write_probe", probe)
    for name in ("first.csv", "second.csv"):
        Path(name).write_text("a,b\n1,2\n", encoding="utf-8")
    if batch:
        argv = ["batch", "convert", "first.csv", "second.csv", "--output-dir", "~/exports"]
        expected = [home / "exports" / name for name in ("first.xlsx", "second.xlsx")]
    else:
        argv = ["convert", "first.csv", "--output", "~/chosen.xlsx"]
        expected = [home / "chosen.xlsx"]

    code = main([*argv, "--to", "xlsx", "--json"], runtime_port=batch_runtime)
    result = json.loads(capsys.readouterr().out)
    assert code == 0, result
    assert probed == [home.resolve()]
    assert all(target.is_file() for target in expected)
    assert not list(literal.iterdir())
