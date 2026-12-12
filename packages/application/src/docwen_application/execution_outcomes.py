"""Terminal facts for local conversions after Application has finished staging."""

from __future__ import annotations

from typing import Literal

from docwen_core.models.artifact import ArtifactManifest
from docwen_core.models.result import ConversionErrorInfo, ConversionMetrics, ConversionResult

type BatchStopReason = Literal["previous_failure", "timeout", "interrupted"]


def stopped_result(task_id: str, *, reason: BatchStopReason, unconfirmed: bool = False) -> ConversionResult:
    """Unsubmitted inputs and still-running workers have different retry semantics."""
    error_type, message = {
        "previous_failure": ("batch_stopped_on_error", "Not started because an earlier batch item failed."),
        "timeout": ("operation_timeout", "Not started because the batch deadline expired."),
        "interrupted": ("operation_cancelled", "Not started because the batch was interrupted."),
    }[reason]
    if unconfirmed:
        message = "Cancellation was requested, but the worker did not finish within the bounded wait."
    return ConversionResult(
        task_id=task_id,
        success=False,
        error=ConversionErrorInfo(
            error_type=error_type,
            message=message,
            diagnostic_code="CLI_CANCELLATION_UNCONFIRMED" if unconfirmed else "CLI_NOT_STARTED",
            recoverable=not unconfirmed,
        ),
        metrics=ConversionMetrics(
            extra={
                "execution_state": "cancellation_unconfirmed" if unconfirmed else "not_started",
                "stop_reason": reason,
            }
        ),
    )


def execution_state(result: object) -> str:
    """Only stopped items have a special state outside the processed counts."""
    extra = getattr(getattr(result, "metrics", None), "extra", None)
    state = extra.get("execution_state", "") if isinstance(extra, dict) else ""
    return state if state in {"not_started", "cancellation_unconfirmed"} else ""


def retained_outputs(result: ConversionResult) -> tuple[ArtifactManifest, ...]:
    """Report only finalized files from a failed local task, never a Machine staging tree.

    The local controller strips private stages and forwards only finalizer manifests.
    A failed plugin may also have finalized requested intermediates successfully.
    Do not infer publication from the existence of a file or a suggested name.
    """
    if not isinstance(result, ConversionResult) or result.success or not result.artifacts:
        return ()
    if not any(item.code in {"FINALIZER_DONE", "FINALIZER_PARTIAL"} for item in result.diagnostics):
        return ()
    return tuple(
        artifact
        for artifact in result.artifacts
        if artifact.staging_path
        and artifact.size_bytes is not None
        and artifact.sha256
        and not artifact.metadata.get("skipped")
        and not artifact.metadata.get("reused_input")
        and not artifact.metadata.get("document_node_reused")
    )
