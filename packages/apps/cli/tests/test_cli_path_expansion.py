from __future__ import annotations

import json
import os
from pathlib import Path

import pytest

from docwen_cli.utils import expand_paths

pytestmark = pytest.mark.integration


def test_expand_paths_accepts_powershell_drag_and_drop_quoting(tmp_path: Path) -> None:
    source = tmp_path / "dragged input.md"
    source.write_text("payload", encoding="utf-8")
    expected = [str(source.resolve())]

    for raw in (
        str(source),
        f"'{source}'",
        f'"{source}"',
        f"& '{source}'",
        f'   & "{source}"   ',
    ):
        assert expand_paths([raw]) == expected


def test_expand_paths_recurses_directories_without_extension_prefilter(tmp_path: Path) -> None:
    top = tmp_path / "top.md"
    nested = tmp_path / "nested" / "payload.unknown"
    deeper = tmp_path / "nested" / "deeper" / "report.docx"
    for path in (top, nested, deeper):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(path.name, encoding="utf-8")

    assert expand_paths([str(tmp_path)]) == [
        str(deeper.resolve()),
        str(nested.resolve()),
        str(top.resolve()),
    ]


def test_expand_paths_preserves_first_seen_order_and_deduplicates(tmp_path: Path) -> None:
    first = tmp_path / "b.docx"
    second = tmp_path / "a.docx"
    nested = tmp_path / "nested" / "c.docx"
    for path in (first, second, nested):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(path.name, encoding="utf-8")

    assert expand_paths([str(first), str(second), str(first), str(tmp_path)]) == [
        str(first.resolve()),
        str(second.resolve()),
        str(nested.resolve()),
    ]


def test_expand_paths_prunes_tool_directories_but_keeps_explicit_files(tmp_path: Path) -> None:
    kept = tmp_path / "keep.docx"
    hidden = tmp_path / ".GIT" / "hidden.docx"
    dependency = tmp_path / "node_modules" / "dependency.docx"
    for path in (kept, hidden, dependency):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(path.name, encoding="utf-8")

    assert expand_paths([str(tmp_path)]) == [str(kept.resolve())]
    assert expand_paths([str(hidden)]) == [str(hidden.resolve())]


def _deny_scan(monkeypatch, blocked: Path):
    original = os.scandir

    def guarded(path):
        if isinstance(path, (str, os.PathLike)) and os.path.abspath(path) == str(blocked):
            raise PermissionError(13, "permission denied", str(blocked))
        return original(path)

    monkeypatch.setattr(os, "scandir", guarded)


@pytest.mark.parametrize("readable", [True, False])
@pytest.mark.parametrize("command", ["convert", "validate"])
def test_batch_preserves_unreadable_subtree_as_failure(tmp_path, monkeypatch, capsys, readable, command):
    from tests.support.cli import make_controller_mock_with_cancellation

    from docwen_cli.commands import convert
    from docwen_cli.commands.execution_v3 import execute_execution, preflight_execution
    from docwen_cli.main import _build_parser
    from docwen_core.models.result import ConversionResult

    from .capability_fixtures import bundled_available_runtime_catalog

    folder = tmp_path / "folder"
    blocked = folder / "nested" / "denied"
    blocked.mkdir(parents=True)
    (blocked / "hidden.md").write_text("private", encoding="utf-8")
    source = folder / "good.md"
    if readable:
        source.write_text("# good", encoding="utf-8")
    argv = ["batch", command, str(folder), "--json"]
    if command == "convert":
        argv += ["--to", "docx", "--output-dir", str(tmp_path / "out")]
    args = _build_parser().parse_args(argv)
    with monkeypatch.context() as patch:
        _deny_scan(patch, blocked)
        assert preflight_execution(args) is None
    # Returning access must not silently change the frozen failure into an input.
    # Also cover a denied path that cannot even be resolved during JSON output.
    if command == "validate":
        original_resolve = Path.resolve

        def resolve(path, *args, **kwargs):
            if path == blocked:
                raise PermissionError(str(blocked))
            return original_resolve(path, *args, **kwargs)

        monkeypatch.setattr(Path, "resolve", resolve)
    catalog = bundled_available_runtime_catalog()
    monkeypatch.setattr(convert, "runtime_route_catalog", lambda _controller: catalog)
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.execute_single.return_value = ConversionResult(task_id="ok", success=True)
    assert execute_execution(args, controller) == (9 if readable else 2)
    output = capsys.readouterr()
    assert not output.err
    payload = json.loads(output.out)
    assert payload["success"] is False
    data = payload["data"]
    assert data["total"] == 1 + int(readable)
    assert data["failed"] == 1 and data["succeeded"] == int(readable)
    failed = data["results"][-1]
    assert failed["input"] == str(blocked)
    assert failed["error"]["code"] == "invalid_input"
    assert failed["error"]["details"] == "DIRECTORY_SCAN_FAILED"
    assert controller.execute_single.call_count == int(readable)
    if readable:
        assert data["results"][0]["input"] == str(source)


@pytest.mark.parametrize("preview", [False, True])
def test_incomplete_merge_rejected_before_runtime_and_destination_probe(tmp_path, monkeypatch, capsys, preview):
    from docwen_cli.commands import execution_v3
    from docwen_cli.main import main

    folder = tmp_path / "inputs"
    blocked = folder / "nested" / "denied"
    blocked.mkdir(parents=True)
    for name in ("a.csv", "b.csv"):
        (folder / name).write_text("number,value\n1,2\n", encoding="utf-8")
    _deny_scan(monkeypatch, blocked)
    monkeypatch.setattr(execution_v3, "_directory_accepts_write_probe", lambda _: pytest.fail("unexpected write probe"))
    output = tmp_path / "out.xlsx"
    argv = ["merge", "tables", str(folder), "--output", str(output), "--json"]
    if preview:
        argv.append("--dry-run")
    assert main(argv, runtime_port_factory=lambda: pytest.fail("unexpected startup")) == 2
    captured = capsys.readouterr()
    assert not captured.err
    error = json.loads(captured.out)["error"]
    assert error["code"] == "invalid_input"
    assert [entry["path"] for entry in error["details"]["invalid_inputs"]] == [str(blocked)]
    assert not output.exists()


def test_nested_merge_accepts_complete_scan_and_reports_partial_scan_in_english(tmp_path, monkeypatch, capsys):
    from PIL import Image

    from docwen_cli import i18n
    from docwen_cli.main import main

    from ._convert_aggregate_support import _aggregate_controller

    folder = tmp_path / "inputs"
    nested = folder / "nested"
    nested.mkdir(parents=True)
    for path in (folder / "one.png", nested / "two.png"):
        Image.new("RGB", (2, 2)).save(path)
    argv = ["merge", "images", str(folder), "--output", str(tmp_path / "out.tif"), "--dry-run", "--lang", "en_US"]
    previous = i18n.get_cli_locale()
    try:
        assert main(argv, controller=_aggregate_controller()) == 0
        assert str(nested / "two.png") in capsys.readouterr().out
        _deny_scan(monkeypatch, nested)
        assert main(argv) == 2
        failure = capsys.readouterr().err
        assert "Directory scan incomplete" in failure
        assert str(nested) in failure
    finally:
        i18n.init_cli_locale(previous)
