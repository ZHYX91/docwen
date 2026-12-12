"""Unit tests for CLI aggregate (merge) execution path.

Tests verify:
- _execute_aggregate builds a single ConversionRequest with all input_refs
- _execute_aggregate fails for fewer than 2 valid files
- execute_convert routes merge-* actions to aggregate path
- is_aggregate_action integration in CLI context
"""

from __future__ import annotations

import json
from unittest.mock import MagicMock, patch

import pytest

from ._convert_aggregate_support import (
    _accept_files,
    _aggregate_controller,
    _aggregate_routes,
    _fake_args,
    _inspection_map,
)

pytestmark = pytest.mark.unit


# ── is_aggregate_action integration ─────────────────────────────────────────


class TestIsAggregateActionCLI:
    """Verify is_aggregate_action is importable and correct in CLI context."""

    def test_import_from_application(self) -> None:
        from docwen_application.commands.aggregate import is_aggregate_action

        assert callable(is_aggregate_action)

    def test_merge_pdfs_is_aggregate(self) -> None:
        from docwen_application.commands.aggregate import is_aggregate_action

        assert is_aggregate_action("merge_pdfs") is True

    def test_convert_is_not_aggregate(self) -> None:
        from docwen_application.commands.aggregate import is_aggregate_action

        assert is_aggregate_action("convert") is False


# ── _execute_aggregate helper ───────────────────────────────────────────────


class TestExecuteAggregate:
    """Test the _execute_aggregate() helper in convert.py."""

    def test_builds_multi_input_request(self) -> None:
        """_execute_aggregate builds a single request with all input_refs."""

        from docwen_cli.commands.convert import _execute_aggregate
        from docwen_core.models.result import ConversionResult

        mock_controller = MagicMock()
        mock_controller.execute_aggregate.return_value = ConversionResult(task_id="agg-1", success=True)

        args = _fake_args(
            {
                "command": "merge-pdfs",
                "files": ["/test/a.pdf", "/test/b.pdf", "/test/c.pdf"],
                "output": "/out/merged.pdf",
            }
        )

        exit_code = _execute_aggregate(
            mock_controller,
            action="merge_pdfs",
            files=["/test/a.pdf", "/test/b.pdf", "/test/c.pdf"],
            target_format="pdf",
            options={},
            args=args,  # type: ignore[arg-type]
            inspections=_inspection_map(["/test/a.pdf", "/test/b.pdf", "/test/c.pdf"]),
            routes_by_file=_aggregate_routes(["/test/a.pdf", "/test/b.pdf", "/test/c.pdf"], "merge_pdfs", "pdf"),
        )

        mock_controller.execute_aggregate.assert_called_once()
        called_request, called_action = mock_controller.execute_aggregate.call_args.args
        assert called_action == "merge_pdfs"
        assert len(called_request.input_refs) == 3
        assert exit_code == 0

    def test_merge_tables_request_preserves_concrete_formats_and_spreadsheet_category(self) -> None:
        """Aggregate refs retain content formats plus their category fallback."""

        from docwen_cli.commands.convert import _execute_aggregate
        from docwen_core.models.result import ConversionResult

        mock_controller = MagicMock()
        mock_controller.execute_aggregate.return_value = ConversionResult(task_id="agg-tables", success=True)

        args = _fake_args(
            {
                "command": "merge",
                "command_path": "merge tables",
                "action": "merge_tables",
                "files": ["/test/a.xlsx", "/test/b.csv"],
                "mode": "cell",
            }
        )

        exit_code = _execute_aggregate(
            mock_controller,
            action="merge_tables",
            files=["/test/a.xlsx", "/test/b.csv"],
            target_format="xlsx",
            options={"merge_mode": "cell"},
            args=args,  # type: ignore[arg-type]
            inspections=_inspection_map(["/test/a.xlsx", "/test/b.csv"]),
            routes_by_file=_aggregate_routes(["/test/a.xlsx", "/test/b.csv"], "merge_tables", "xlsx"),
        )

        called_request, called_action = mock_controller.execute_aggregate.call_args.args
        assert exit_code == 0
        assert called_action == "merge_tables"
        assert called_request.action_name == "merge_tables"
        assert called_request.target_format == "xlsx"
        assert [ref.format for ref in called_request.input_refs] == ["xlsx", "csv"]
        assert [ref.category for ref in called_request.input_refs] == ["spreadsheet", "spreadsheet"]

    def test_merge_images_to_tiff_request_preserves_formats_and_image_category(self) -> None:
        """Public TIFF wording keeps concrete inputs and the image fallback."""

        from docwen_cli.commands.convert import _execute_aggregate
        from docwen_core.models.result import ConversionResult

        mock_controller = MagicMock()
        mock_controller.execute_aggregate.return_value = ConversionResult(task_id="agg-images", success=True)

        args = _fake_args(
            {
                "command": "merge",
                "command_path": "merge images",
                "action": "merge_images_to_tiff",
                "files": ["/test/a.png", "/test/b.jpg"],
            }
        )

        exit_code = _execute_aggregate(
            mock_controller,
            action="merge_images_to_tiff",
            files=["/test/a.png", "/test/b.jpg"],
            target_format="tiff",
            options={},
            args=args,  # type: ignore[arg-type]
            inspections=_inspection_map(["/test/a.png", "/test/b.jpg"]),
            routes_by_file=_aggregate_routes(["/test/a.png", "/test/b.jpg"], "merge_images_to_tiff", "tiff"),
        )

        called_request, called_action = mock_controller.execute_aggregate.call_args.args
        assert exit_code == 0
        assert called_action == "merge_images_to_tiff"
        assert called_request.action_name == "merge_images_to_tiff"
        assert called_request.target_format == "tif"
        assert [ref.format for ref in called_request.input_refs] == ["png", "jpeg"]
        assert [ref.category for ref in called_request.input_refs] == ["image", "image"]

    def test_fewer_than_two_files_returns_localized_error(
        self,
        capsys: pytest.CaptureFixture[str],
    ) -> None:
        """_execute_aggregate rejects single-file aggregate requests."""
        from docwen_cli.commands.convert import _execute_aggregate

        mock_controller = MagicMock()

        args = _fake_args(
            {
                "command": "merge-pdfs",
                "files": ["/test/only.pdf"],
            }
        )

        exit_code = _execute_aggregate(
            mock_controller,
            action="merge_pdfs",
            files=["/test/only.pdf"],
            target_format="pdf",
            options={},
            args=args,  # type: ignore[arg-type]
            routes_by_file=_aggregate_routes(["/test/only.pdf"], "merge_pdfs", "pdf"),
        )

        # Should return non-zero exit code
        assert exit_code != 0
        # Should NOT try to execute
        mock_controller.execute_aggregate.assert_not_called()
        stderr = capsys.readouterr().err
        assert "cli.messages.error_aggregate_need_two" not in stderr
        assert "{count}" not in stderr
        assert "1" in stderr

    def test_failure_result_returns_error_code(self) -> None:
        """_execute_aggregate returns error code when conversion fails."""
        from docwen_cli.commands.convert import _execute_aggregate
        from docwen_core.models.result import ConversionErrorInfo, ConversionResult

        mock_controller = MagicMock()
        mock_controller.execute_aggregate.return_value = ConversionResult(
            task_id="agg-fail",
            success=False,
            error=ConversionErrorInfo(error_type="conversion_failed", message="merge error"),
        )

        args = _fake_args(
            {
                "command": "merge-pdfs",
                "files": ["/test/a.pdf", "/test/b.pdf"],
            }
        )

        exit_code = _execute_aggregate(
            mock_controller,
            action="merge_pdfs",
            files=["/test/a.pdf", "/test/b.pdf"],
            target_format="pdf",
            options={},
            args=args,  # type: ignore[arg-type]
            inspections=_inspection_map(["/test/a.pdf", "/test/b.pdf"]),
            routes_by_file=_aggregate_routes(["/test/a.pdf", "/test/b.pdf"], "merge_pdfs", "pdf"),
        )

        assert exit_code != 0

    def test_exception_returns_error_code(self) -> None:
        """_execute_aggregate handles exceptions gracefully."""
        from docwen_cli.commands.convert import _execute_aggregate

        mock_controller = MagicMock()
        mock_controller.execute_aggregate.side_effect = RuntimeError("runtime down")

        args = _fake_args(
            {
                "command": "merge-pdfs",
                "files": ["/test/a.pdf", "/test/b.pdf"],
            }
        )

        exit_code = _execute_aggregate(
            mock_controller,
            action="merge_pdfs",
            files=["/test/a.pdf", "/test/b.pdf"],
            target_format="pdf",
            options={},
            args=args,  # type: ignore[arg-type]
            inspections=_inspection_map(["/test/a.pdf", "/test/b.pdf"]),
            routes_by_file=_aggregate_routes(["/test/a.pdf", "/test/b.pdf"], "merge_pdfs", "pdf"),
        )

        assert exit_code != 0

    def test_json_mode_presenter_called(self) -> None:
        """_execute_aggregate uses JsonPresenter when --json is set."""
        from docwen_cli.commands.convert import _execute_aggregate
        from docwen_core.models.result import ConversionResult

        mock_controller = MagicMock()
        mock_controller.execute_aggregate.return_value = ConversionResult(task_id="agg-json", success=True)

        args = _fake_args(
            {
                "command": "merge-pdfs",
                "files": ["/test/a.pdf", "/test/b.pdf"],
                "json": True,
            }
        )

        exit_code = _execute_aggregate(
            mock_controller,
            action="merge_pdfs",
            files=["/test/a.pdf", "/test/b.pdf"],
            target_format="pdf",
            options={},
            args=args,  # type: ignore[arg-type]
            json_mode=True,
            inspections=_inspection_map(["/test/a.pdf", "/test/b.pdf"]),
            routes_by_file=_aggregate_routes(["/test/a.pdf", "/test/b.pdf"], "merge_pdfs", "pdf"),
        )

        assert exit_code == 0

    def test_input_refs_preserve_format_and_category(self) -> None:
        """Each FileRef in the aggregate request includes format and category."""
        from docwen_cli.commands.convert import _execute_aggregate
        from docwen_core.models.result import ConversionResult

        mock_controller = MagicMock()
        mock_controller.execute_aggregate.return_value = ConversionResult(task_id="agg-ref", success=True)

        args = _fake_args(
            {
                "command": "merge-tables",
                "files": ["/test/t1.xlsx", "/test/t2.xlsx"],
            }
        )

        _execute_aggregate(
            mock_controller,
            action="merge_tables",
            files=["/test/t1.xlsx", "/test/t2.xlsx"],
            target_format="xlsx",
            options={},
            args=args,  # type: ignore[arg-type]
            inspections=_inspection_map(["/test/t1.xlsx", "/test/t2.xlsx"]),
            routes_by_file=_aggregate_routes(["/test/t1.xlsx", "/test/t2.xlsx"], "merge_tables", "xlsx"),
        )

        called_request = mock_controller.execute_aggregate.call_args.args[0]
        assert len(called_request.input_refs) == 2
        for ref in called_request.input_refs:
            assert ref.format  # format should be populated
            assert ref.category  # category should be populated


# ── Aggregate action routing in execute_convert ─────────────────────────────


class TestExecuteConvertAggregateRouting:
    """Verify execute_convert() routes aggregate actions correctly."""

    def test_merge_pdfs_routes_to_aggregate(self) -> None:
        """The public PDF merge path uses the aggregate controller boundary."""

        from docwen_cli.commands.convert import execute_convert

        mock_controller = _aggregate_controller()

        args = _fake_args(
            {
                "command": "merge",
                "command_path": "merge pdf",
                "action": "merge_pdfs",
                "files": ["/test/a.pdf", "/test/b.pdf"],
            }
        )

        # Mock validate_files to return all files as valid (test paths don't exist)
        with patch(
            "docwen_cli.commands.convert.validate_files",
            side_effect=_accept_files,
        ):
            exit_code = execute_convert(args, controller=mock_controller)  # type: ignore[arg-type]

        assert exit_code == 0
        assert mock_controller.execute_aggregate.call_args.args[1] == "merge_pdfs"

    def test_merge_tables_routes_to_aggregate(self) -> None:
        """The public table merge path uses the aggregate controller boundary."""

        from docwen_cli.commands.convert import execute_convert

        mock_controller = _aggregate_controller()

        args = _fake_args(
            {
                "command": "merge",
                "command_path": "merge tables",
                "action": "merge_tables",
                "files": ["/test/t1.xlsx", "/test/t2.xlsx", "/test/t3.xlsx"],
            }
        )

        with patch(
            "docwen_cli.commands.convert.validate_files",
            side_effect=_accept_files,
        ):
            exit_code = execute_convert(args, controller=mock_controller)  # type: ignore[arg-type]

        assert exit_code == 0
        assert mock_controller.execute_aggregate.call_args.args[1] == "merge_tables"

    def test_merge_images_to_tiff_routes_to_aggregate(self) -> None:
        """merge_images_to_tiff with >=2 files routes to aggregate."""

        from docwen_cli.commands.convert import execute_convert

        mock_controller = _aggregate_controller()

        args = _fake_args(
            {
                "command": "merge",
                "command_path": "merge images",
                "action": "merge_images_to_tiff",
                "files": ["/test/a.png", "/test/b.png"],
            }
        )

        with patch(
            "docwen_cli.commands.convert.validate_files",
            side_effect=_accept_files,
        ):
            exit_code = execute_convert(args, controller=mock_controller)  # type: ignore[arg-type]

        assert exit_code == 0
        assert mock_controller.execute_aggregate.call_args.args[1] == "merge_images_to_tiff"

    def test_aggregate_with_insufficient_files_rejected(self) -> None:
        """aggregate action with only 1 valid file returns error."""

        from docwen_cli.commands.convert import execute_convert

        mock_controller = MagicMock()
        mock_controller.has_runtime = True

        args = _fake_args(
            {
                "command": "merge",
                "command_path": "merge pdf",
                "action": "merge_pdfs",
                "files": ["/test/only.pdf"],
            }
        )

        with patch(
            "docwen_cli.commands.convert.validate_files",
            side_effect=_accept_files,
        ):
            exit_code = execute_convert(args, controller=mock_controller)  # type: ignore[arg-type]

        # Should get an error exit code (need at least 2 files for aggregate)
        assert exit_code != 0
        mock_controller.execute_aggregate.assert_not_called()

    def test_aggregate_no_runtime_returns_error(self) -> None:
        """merge-pdfs without a runtime returns error."""

        from docwen_cli.commands.convert import execute_convert

        mock_controller = MagicMock()
        mock_controller.has_runtime = False

        args = _fake_args(
            {
                "action": "merge_pdfs",
                "files": ["/test/a.pdf", "/test/b.pdf"],
            }
        )

        with patch(
            "docwen_cli.commands.convert.validate_files",
            side_effect=_accept_files,
        ):
            exit_code = execute_convert(args, controller=mock_controller)  # type: ignore[arg-type]

        assert exit_code != 0


@pytest.mark.parametrize("case", ["one", "duplicate", "two", "missing", "unsupported_option"])
def test_merge_dry_run_checks_frozen_inputs_and_options_without_execution(tmp_path, capsys, case):
    from PIL import Image

    from docwen_cli.commands.execution_v3 import execute_execution, preflight_execution
    from docwen_cli.main import _build_parser

    first, second = tmp_path / "one.png", tmp_path / "two.png"
    for source in (first, second):
        Image.new("RGB", (2, 2)).save(source)
    output = tmp_path / "merged.tif"
    files = [str(first), str(second)]
    if case == "one":
        files.pop()
    elif case == "duplicate":
        files[1] = files[0]
    elif case == "missing":
        files.append(str(tmp_path / "missing-*.png"))
    argv = ["merge", "images", *files, "--output", str(output), "--dry-run", "--json"]
    if case == "unsupported_option":
        argv.append("--keep-alpha")
    args = _build_parser().parse_args(argv)
    controller = _aggregate_controller()
    assert preflight_execution(args) is None
    result = execute_execution(args, controller)
    payload = json.loads(capsys.readouterr().out)
    assert result == (0 if case == "two" else 2)
    if case == "two":
        assert payload["data"]["inputs"] == files
        assert payload["data"]["routing"]["target_format"] == "tif"
        assert payload["data"]["routing"]["action_name"] == "merge_images_to_tiff"
        assert payload["data"]["effective_options"] == {}
    elif case == "unsupported_option":
        assert "keep_alpha" in payload["error"]["message"]
    elif case == "missing":
        assert payload["error"]["details"]["invalid_inputs"][0]["path"] == files[-1]
    controller.execute_aggregate.assert_not_called()
    controller.execute_single.assert_not_called()
    controller.prepare_execution_cancellation.assert_not_called()
    assert not output.exists()


@pytest.mark.parametrize("dry_run", [False, True])
def test_merge_requires_one_common_route_even_in_preview(dry_run, capsys):
    from dataclasses import replace

    from docwen_cli.commands.convert import _execute_aggregate

    files = ["/test/a.png", "/test/b.jpg"]
    action = "merge_images_to_tiff"
    routes = _aggregate_routes(files, action, "tif")
    routes[files[1]] = replace(routes[files[1]], id="different-route")
    args = _fake_args({"command_path": "merge images", "dry_run": dry_run, "json": True})
    controller = _aggregate_controller()
    assert _execute_aggregate(controller, action, files, "tif", {}, args, json_mode=True, routes_by_file=routes) == 2
    assert "one canonical runtime route" in json.loads(capsys.readouterr().out)["error"]["message"]
    controller.execute_aggregate.assert_not_called()
