"""Regression tests for literal paths and batch admission accounting."""

from __future__ import annotations

import json
from argparse import Namespace
from pathlib import Path
from types import SimpleNamespace

import pytest
from tests.support.cli import make_controller_mock_with_cancellation

from docwen_cli.commands import convert
from docwen_cli.utils import expand_paths
from docwen_core.models.result import ConversionResult

from ._cli_contract_support import _make_execution_args
from .capability_fixtures import bundled_available_runtime_catalog

pytestmark = pytest.mark.integration


def test_literal_bracketed_file_takes_precedence_over_glob(tmp_path: Path) -> None:
    literal = tmp_path / "Report [1].md"
    other = tmp_path / "Report 1.md"
    literal.write_text("intended", encoding="utf-8")
    other.write_text("unrelated", encoding="utf-8")

    assert expand_paths([str(literal)]) == [str(literal.resolve())]
    assert expand_paths([f'"{literal}"']) == [str(literal.resolve())]
    other.unlink()
    assert expand_paths([str(literal)]) == [str(literal.resolve())]

    folder = tmp_path / "Archive [2026]"
    folder.mkdir()
    nested = folder / "note.md"
    nested.write_text("content", encoding="utf-8")
    assert expand_paths([str(folder)]) == [str(nested.resolve())]
    assert expand_paths([str(folder / "note.md")]) == [str(nested.resolve())]


def test_nonliteral_glob_still_expands_matching_files(tmp_path: Path) -> None:
    first = tmp_path / "Report 1.md"
    second = tmp_path / "Report 2.md"
    for source in (first, second):
        source.write_text("content", encoding="utf-8")
    assert expand_paths([str(tmp_path / "Report [12].md")]) == [str(first.resolve()), str(second.resolve())]


@pytest.mark.parametrize(("json_mode", "quiet"), [(False, False), (False, True), (True, False)])
@pytest.mark.parametrize("explicit_batch", [False, True])
@pytest.mark.parametrize("missing_first", [False, True])
def test_actual_batch_summary_counts_rejected_input_in_every_mode(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    json_mode: bool,
    quiet: bool,
    explicit_batch: bool,
    missing_first: bool,
) -> None:
    good = tmp_path / "good.md"
    good.write_text("# valid", encoding="utf-8")
    files = [str(good), str(tmp_path / "missing.md")]
    if missing_first:
        files.reverse()
    args = _make_execution_args(
        json=json_mode, quiet=quiet, batch=explicit_batch, files=files, continue_on_error=explicit_batch
    )
    args.command = "batch" if explicit_batch else "convert"
    args.batch_command = "convert" if explicit_batch else None
    args.to = "docx"
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.execute_single.return_value = ConversionResult(task_id="good", success=True)
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)

    assert convert.execute_convert(args, controller) == 9
    controller.execute_single.assert_called_once()
    assert controller.execute_single.call_args.args[0].input_refs[0].path == str(good)
    captured = capsys.readouterr()
    if json_mode:
        payload = json.loads(captured.out)
        assert payload["success"] is False
        assert payload["error"]["code"] == "batch_partial_failure"
        assert {key: payload["data"][key] for key in ("total", "succeeded", "failed")} == {
            "total": 2,
            "succeeded": 1,
            "failed": 1,
        }
        assert [item["input"] for item in payload["data"]["results"]] == files
        assert captured.err == ""
    elif quiet:
        assert captured.out == captured.err == ""
    else:
        assert "总计: 2 文件  |  成功: 1  |  失败: 1" in captured.out


@pytest.mark.parametrize(("json_mode", "quiet"), [(False, False), (False, True), (True, False)])
@pytest.mark.parametrize("explicit_batch", [False, True])
def test_invalid_batch_member_reaches_result_accounting_in_every_mode(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    json_mode: bool,
    quiet: bool,
    explicit_batch: bool,
) -> None:
    good = str(tmp_path / "good.md")
    missing = str(tmp_path / "missing.md")
    Path(good).write_text("# valid", encoding="utf-8")
    args = Namespace(
        command="batch" if explicit_batch else "convert",
        batch_command="convert" if explicit_batch else None,
        action="",
        to="md",
        files=[good, missing],
        batch=explicit_batch,
        json=json_mode,
        quiet=quiet,
        timeout=3,
        jobs=1,
    )
    monkeypatch.setattr(
        convert,
        "validate_files",
        lambda _files, **_kwargs: ([good], [(missing, "missing file")], []),
    )
    monkeypatch.setattr(convert, "validate_execution_options", lambda _args: None)
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: object())
    monkeypatch.setattr(
        convert,
        "_resolve_runtime_routes",
        lambda *_args, **_kwargs: {good: SimpleNamespace(options=())},
    )
    monkeypatch.setattr(convert, "build_execution_options", lambda *_args, **_kwargs: {})

    calls: list[tuple[list[str], dict[str, object]]] = []

    def record_batch(_controller, selected, *_args, **kwargs):
        calls.append((selected, kwargs))
        return 9

    monkeypatch.setattr(convert, "_execute_batch", record_batch)
    assert convert.execute_convert(args, SimpleNamespace(has_runtime=True)) == 9
    assert len(calls) == 1
    assert calls[0][0] == [good, missing]
    rejected = calls[0][1]["preflight"]
    assert isinstance(rejected, dict) and rejected[missing].error.message == "missing file"


@pytest.mark.parametrize("jobs", [1, 4])
@pytest.mark.parametrize("command", ["batch convert", "batch validate"])
@pytest.mark.parametrize("keep_going", [False, True])
@pytest.mark.parametrize("missing_index", [0, 1, 2])
def test_batch_admission_limits_submissions_in_input_order(
    tmp_path, monkeypatch, capsys, jobs, command, keep_going, missing_index
):
    good = [tmp_path / f"good-{i}.md" for i in range(3)]
    for path in good:
        path.write_text("# valid", encoding="utf-8")
    files = list(map(str, good))
    files.insert(missing_index, str(tmp_path / "absent.md"))
    files.append(str(tmp_path / "also-absent.md"))
    from docwen_cli.commands.execution_v3 import execute_execution
    from docwen_cli.main import _build_parser

    argv = [*command.split(), *files, "--jobs", str(jobs), "--json"]
    if command == "batch convert":
        argv.extend(["--to", "docx", "--output-dir", str(tmp_path / "out")])
    if keep_going:
        argv.append("--continue-on-error")
    args = _build_parser().parse_args(argv)
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.execute_single.return_value = ConversionResult(task_id="good", success=True)
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)

    expected = list(map(str, good)) if keep_going else files[:missing_index]
    assert execute_execution(args, controller) == (9 if expected else 2)
    submitted = [call.args[0].input_refs[0].path for call in controller.execute_single.call_args_list]
    assert sorted(submitted) == sorted(expected)
    if jobs == 1:
        assert submitted == expected
    captured = capsys.readouterr()
    assert not captured.err
    payload = json.loads(captured.out)
    assert payload["command"] == command
    data = payload["data"]
    assert data["total"] == 5 and data["processed"] == len(expected) + 2
    assert data["not_started"] == 3 - len(expected)
    assert [item["input"] for item in data["results"]] == files
    for index, item in enumerate(data["results"]):
        if index in (missing_index, 4):
            assert item["error"]["code"] == "invalid_input"
            assert item["error"]["message"] and item["details"] == {}
        elif files[index] in expected:
            assert item["success"]
        else:
            assert item["details"] == {"execution_state": "not_started", "stop_reason": "previous_failure"}
            assert item["error"]["code"] == "batch_stopped_on_error"


@pytest.mark.parametrize("keep_going", [False, True])
def test_batch_keeps_each_rejection_without_runtime(tmp_path, capsys, keep_going):
    empty = tmp_path / "empty.docx"
    empty.touch()
    files = [str(tmp_path / "absent.md"), str(empty), str(tmp_path / "second.md")]
    args = _make_execution_args(
        json=True,
        batch=True,
        command_path="batch convert",
        to="docx",
        files=files,
        continue_on_error=keep_going,
    )
    assert convert.execute_convert(args) == 2
    captured = capsys.readouterr()
    assert not captured.err
    payload = json.loads(captured.out)
    assert payload["error"]["code"] == "invalid_input"
    data = payload["data"]
    assert data["total"] == data["processed"] == data["failed"] == 3 and data["not_started"] == 0
    assert [item["input"] for item in data["results"]] == files
    assert [item["error"]["code"] for item in data["results"]] == ["invalid_input", "file_empty", "invalid_input"]


@pytest.mark.parametrize("keep_going", [True, False])
def test_per_file_route_failure_does_not_discard_known_admission_failures(tmp_path, monkeypatch, capsys, keep_going):
    from ._cli_contract_support import _write_ooxml

    sheet = tmp_path / "unsupported.xlsx"
    _write_ooxml(sheet)
    files = [str(tmp_path / name) for name in ("before.md", sheet.name, "after.md", "missing.md")]
    for index in (0, 2):
        Path(files[index]).write_text("# valid", encoding="utf-8")
    args = _make_execution_args(
        command="batch",
        batch_command="validate",
        command_path="batch validate",
        batch=True,
        action="validate",
        json=True,
        to="",
        files=files,
        jobs=4,
        continue_on_error=keep_going,
    )
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.execute_single.return_value = ConversionResult(task_id="validated", success=True)
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)
    assert convert.execute_convert(args, controller) == 9
    items = json.loads(capsys.readouterr().out)["data"]["results"]
    assert [item["input"] for item in items] == files
    assert items[0]["success"]
    assert "No canonical runtime route" in items[1]["error"]["message"]
    assert items[2]["success"] == keep_going
    if not keep_going:
        assert items[2]["details"]["execution_state"] == "not_started"
    assert items[3]["error"]["code"] == "invalid_input"
    assert controller.execute_single.call_count == (2 if keep_going else 1)


def test_batch_confirmation_keeps_typed_inspection_and_hint(tmp_path, capsys):
    source = tmp_path / "layout.docx"
    source.write_bytes(b"%PDF-1.4\n")
    args = _make_execution_args(json=True, batch=True, command_path="batch convert", files=[str(source)])
    assert convert.execute_convert(args) == 2
    payload = json.loads(capsys.readouterr().out)
    [item] = payload["data"]["results"]
    assert item["error"] == payload["error"]
    assert item["error"]["code"] == "file_format_confirmation_required"
    assert item["error"]["details"]["admission"]["detected_format"] == "pdf"
    assert "--use-detected-format" in item["error"]["hint"]


def test_batch_dry_run_rejects_multiple_inputs_even_if_only_one_is_valid(tmp_path, monkeypatch, capsys):
    source = tmp_path / "valid.md"
    source.write_text("# valid", encoding="utf-8")
    args = _make_execution_args(
        json=True,
        batch=True,
        dry_run=True,
        command_path="batch convert",
        to="docx",
        files=[str(tmp_path / "missing.md"), str(source)],
    )
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)
    assert convert.execute_convert(args, controller) == 2
    assert "--dry-run" in json.loads(capsys.readouterr().out)["error"]["message"]
    controller.execute_single.assert_not_called()


@pytest.mark.parametrize("keep_going", [False, True])
def test_mixed_batch_options_keep_per_item_results(tmp_path, monkeypatch, capsys, keep_going):
    from docwen_cli.commands.execution_v3 import execute_execution
    from docwen_cli.main import _build_parser

    from ._cli_contract_support import _write_ooxml

    files = [tmp_path / name for name in ("before.docx", "page.html", "after.docx", "absent.md")]
    for file in (files[0], files[2]):
        _write_ooxml(file)
    files[1].write_text("<!doctype html><html><body>Hello</body></html>", encoding="utf-8")
    argv = [
        "batch",
        "convert",
        *map(str, files),
        "--to",
        "md",
        "--output-dir",
        str(tmp_path / "out"),
        "--table-merge-strategy",
        "fill",
        "--json",
    ]
    if keep_going:
        argv.append("--continue-on-error")
    args = _build_parser().parse_args(argv)
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.execute_single.return_value = ConversionResult(task_id="good", success=True)
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)

    assert execute_execution(args, controller) == 9
    items = json.loads(capsys.readouterr().out)["data"]["results"]
    assert [item["input"] for item in items] == list(map(str, files))
    assert items[0]["success"]
    assert "table_merge_strategy" in items[1]["error"]["message"]
    assert items[2]["success"] == keep_going
    if not keep_going:
        assert items[2]["details"]["execution_state"] == "not_started"
    assert items[3]["error"]["code"] == "invalid_input"
    assert controller.execute_single.call_count == (2 if keep_going else 1)


@pytest.mark.parametrize("missing", ["Missing[2026].md", "missing-*.md", "missing-?.md", "empty"])
def test_batch_validate_counts_each_unmatched_argument(tmp_path, monkeypatch, capsys, missing):
    from docwen_cli.commands.execution_v3 import execute_execution
    from docwen_cli.main import _build_parser

    good = tmp_path / "valid.md"
    good.write_text("# valid", encoding="utf-8")
    absent = tmp_path / missing
    if missing == "empty":
        absent.mkdir()
    files = [str(good), str(absent)]
    args = _build_parser().parse_args(["batch", "validate", *files, "--json"])
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.execute_single.return_value = ConversionResult(task_id="good", success=True)
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)

    assert execute_execution(args, controller) == 9
    data = json.loads(capsys.readouterr().out)["data"]
    assert data["total"] == 2 and data["failed"] == 1
    assert [item["input"] for item in data["results"]] == files
    assert data["results"][1]["error"]["code"] == "invalid_input"


@pytest.mark.parametrize("pattern", ["directory", "glob"])
@pytest.mark.parametrize("preflight", [False, True])
def test_password_prompt_rejects_expanded_inputs_before_runtime(tmp_path, monkeypatch, capsys, pattern, preflight):
    from docwen_cli.commands.execution_v3 import execute_execution, preflight_execution
    from docwen_cli.main import _build_parser

    folder = tmp_path / "sheets"
    folder.mkdir()
    for name in ("a.csv", "b.csv"):
        (folder / name).write_text("a,b,c\n1,2,3\n", encoding="utf-8")
    raw = str(folder if pattern == "directory" else folder / "*.csv")
    args = _build_parser().parse_args(
        [
            "convert",
            raw,
            "--to",
            "xlsx",
            "--output-dir",
            str(tmp_path / "out"),
            "--spreadsheet-password-prompt",
            "--json",
        ]
    )
    monkeypatch.setattr("getpass.getpass", lambda *_: pytest.fail("must reject before prompting"))
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    if preflight:
        assert preflight_execution(args) is None
        assert len(args._docwen_expanded_inputs) == 2
        result = execute_execution(args, controller)
    else:
        result = convert.execute_convert(args, controller)
    assert result == 2
    assert "exactly one input" in json.loads(capsys.readouterr().out)["error"]["message"]
    controller.describe_runtime_capabilities.assert_not_called()
    controller.execute_single.assert_not_called()


def test_parallel_failures_distinguish_submissions_from_completed_and_unstarted(tmp_path, monkeypatch, capsys):
    from threading import Barrier

    from docwen_cli.commands.execution_v3 import execute_execution
    from docwen_cli.main import _build_parser
    from docwen_core.models.result import ConversionErrorInfo

    files = [tmp_path / f"input-{i}.md" for i in range(3)]
    for file in files:
        file.write_text("# example", encoding="utf-8")
    args = _build_parser().parse_args(
        ["batch", "convert", *map(str, files), "--jobs", "2", "--to", "docx", "--output-dir", str(tmp_path / "out")]
    )
    barrier = Barrier(2)

    def fail(request):
        barrier.wait(timeout=5)
        return ConversionResult(
            task_id=request.request_id,
            success=False,
            error=ConversionErrorInfo(error_type="conversion_failed", message="failed"),
        )

    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.execute_single.side_effect = fail
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)
    monkeypatch.setattr(convert.os, "cpu_count", lambda: 2)
    assert execute_execution(args, controller) == 1
    assert controller.execute_single.call_count == 2
    output = capsys.readouterr()
    assert output.err.splitlines()[:4] == [
        "已提交 1/3",
        "已提交 2/3",
        "已完成 1/3，失败 1",
        "已完成 2/3，失败 2",
    ]
    assert "已完成" not in output.err.splitlines()
    assert "CLI_NOT_STARTED" in output.err
    assert "成功: 0  |  失败: 2  |  未开始: 1" in output.out
