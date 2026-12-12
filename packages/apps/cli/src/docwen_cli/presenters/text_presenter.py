"""Text output presenter — formats results for human-readable terminal output."""

from __future__ import annotations

import sys
from typing import Any

from docwen_application.execution_outcomes import execution_state, retained_outputs
from docwen_cli.i18n import cli_t


class TextPresenter:
    """Formats conversion results as plain text for terminal output.

    Writes result messages to stdout; progress/errors go to stderr
    following the stdout/stderr contract in CLI契约规范.md §7.
    """

    def __init__(self, *, quiet: bool = False, verbose: bool = False) -> None:
        self._quiet = quiet
        self._verbose = verbose

    # ── Single result ──────────────────────────────────────────────

    def present_single(self, result: Any) -> None:
        """Present a single-file conversion result."""
        success = getattr(result, "success", False)
        if success:
            self._output(self._format_success(result))
            self._present_warnings(result)
        else:
            self._error(self._format_failure(result))
            self._present_retained_outputs(result)

    def _present_retained_outputs(self, result: Any) -> None:
        for artifact in retained_outputs(result):
            self._error(f"{cli_t('cli.result.retained')} → {artifact.staging_path}")

    def _format_success(self, result: Any) -> str:
        """Format a successful conversion result."""
        artifacts = getattr(result, "artifacts", [])
        if artifacts:
            primary = artifacts[0]
            output_path = (
                getattr(primary, "staging_path", "") or getattr(primary, "path", "") or getattr(primary, "location", "")
            )
            if output_path:
                return f"{cli_t('cli.result.success')} → {output_path}"
        return cli_t("cli.result.success")

    def _format_failure(self, result: Any) -> str:
        """Format a failed conversion result."""
        return f"{cli_t('cli.messages.error_prefix')}: {self._failure_message(result)}"

    @staticmethod
    def _failure_message(result: Any) -> str:
        """Translate structured outcomes at the terminal boundary only."""
        error = getattr(result, "error", None)
        code = getattr(error, "diagnostic_code", "")
        extra = getattr(getattr(result, "metrics", None), "extra", None) or {}
        if code == "CLI_CANCELLATION_UNCONFIRMED":
            return cli_t("cli.result.unconfirmed")
        if code == "CLI_NOT_STARTED":
            match extra.get("stop_reason"):
                case "previous_failure":
                    return cli_t("cli.result.previous_failure")
                case "timeout":
                    return cli_t("cli.result.timeout")
                case "interrupted":
                    return cli_t("cli.result.interrupted")
        if (
            code in {"FINALIZER_PARTIAL", "FINALIZER_FAILED"}
            and {"placed_artifacts", "attempted_artifacts", "output_dir"} <= extra.keys()
        ):
            return cli_t(
                "cli.result.placement",
                # The finalizer also counts existing, skipped files as placed.
                placed=len(retained_outputs(result)),
                total=extra["attempted_artifacts"],
                directory=extra["output_dir"],
            )
        return getattr(error, "message", "") or cli_t("cli.result.failed")

    # ── Batch result ──────────────────────────────────────────────

    def present_batch(self, results: list[Any], *, input_files: list[str] | None = None) -> None:
        """Present a batch of conversion results with summary."""
        total = len(results)
        success = sum(1 for r in results if getattr(r, "success", False))
        not_started = sum(execution_state(r) == "not_started" for r in results)
        unconfirmed = sum(execution_state(r) == "cancellation_unconfirmed" for r in results)
        failed = total - success - not_started - unconfirmed

        # Per-file results
        for idx, r in enumerate(results):
            if not self._quiet:
                input_file = input_files[idx] if input_files is not None and idx < len(input_files) else None
                self._present_batch_item(r, input_file=input_file)

        # Summary
        summary = cli_t("cli.result.summary", total=total, success=success, failed=failed)
        if not_started:
            summary += "  |  " + cli_t("cli.result.not_started", count=not_started)
        if unconfirmed:
            summary += "  |  " + cli_t("cli.result.unconfirmed_count", count=unconfirmed)
        self._output("\n" + summary)

    def _present_batch_item(self, result: Any, *, input_file: str | None = None) -> None:
        """Present a single item in a batch."""
        input_path = input_file or getattr(result, "input_file", "") or getattr(result, "task_id", "?")

        if getattr(result, "success", False):
            self._output(f"  OK  {input_path}")
            self._present_warnings(result, input_path=input_path)
        else:
            msg = self._failure_message(result)
            marker = getattr(result.error, "diagnostic_code", "") if execution_state(result) else "FAIL"
            self._error(f"  {marker}  {input_path}: {msg}")
            self._present_retained_outputs(result)

    # ── Generic messages ──────────────────────────────────────────

    def present_message(self, message: str) -> None:
        """Print a plain informational message to stdout."""
        self._output(message)

    def present_error_message(self, message: str) -> None:
        """Print an error message to stderr (text mode contract)."""
        self._error(f"{cli_t('cli.messages.error_prefix')}: {message}")

    def _present_warnings(self, result: Any, *, input_path: str = "") -> None:
        """Write successful-result warning diagnostics to stderr."""
        for diagnostic in getattr(result, "diagnostics", []):
            if getattr(diagnostic, "level", "") != "warning":
                continue
            code = str(getattr(diagnostic, "code", "") or "")
            message = str(getattr(diagnostic, "message", "") or "")
            location = str(getattr(diagnostic, "location", "") or "")
            code_label = f" [{code}]" if code else ""
            file_label = f"{input_path}: " if input_path else ""
            location_label = f" ({location})" if location else ""
            self._warning(f"{cli_t('cli.result.warning')}{code_label}: {file_label}{message}{location_label}")

    # ── Internal I/O ──────────────────────────────────────────────

    def _output(self, text: str) -> None:
        if self._quiet:
            return
        print(text)

    def _error(self, text: str) -> None:
        if self._quiet:
            return
        print(text, file=sys.stderr)

    def _warning(self, text: str) -> None:
        if self._quiet:
            return
        print(text, file=sys.stderr)
