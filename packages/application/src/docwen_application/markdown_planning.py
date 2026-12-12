"""Source-first admission for the two Machine Markdown operations."""

import os
import stat
from collections.abc import Callable
from contextlib import ExitStack
from hashlib import sha256
from pathlib import Path
from typing import Any

from docwen_application.conversion_contracts import (
    MARKDOWN_BOUND_TO_DOCX_CAPABILITY_ID,
    MARKDOWN_RESOURCE_REQUESTS_MEDIA_TYPE,
    ConversionPlanRequest,
    ConversionServiceError,
)
from docwen_application.conversion_requests import shared_markdown_options
from docwen_application.ports.markdown_analysis import MarkdownAnalysisPort
from docwen_core.markdown_analysis import (
    MAX_SOURCE_BYTES,
    MarkdownAnalysis,
    MarkdownAnalysisError,
    MarkdownSource,
    decode_source,
    validate_bindings,
)
from docwen_core.models.artifact import ArtifactManifest
from docwen_core.models.result import ConversionResult


def _analysis_error(exc: MarkdownAnalysisError, source: MarkdownSource | None) -> ConversionServiceError:
    """Project only verified global positions, never the template or source text."""
    if source is not None and exc.code in {
        "segment_unclosed_fence",
        "segment_duplicate_tag",
        "segment_duplicate_source_id",
    }:
        spans = {segment.id: segment.range for segment in source.segments}
        locations = getattr(exc, "locations", ())
        required = 1 if exc.code == "segment_unclosed_fence" else 2
        safe = []
        if isinstance(locations, tuple) and len(locations) == required:
            for point in locations:
                if not isinstance(point, tuple) or len(point) != 3:
                    break
                segment_id, start, end = point
                span = spans.get(segment_id) if isinstance(segment_id, str) else None
                if (
                    span is None
                    or type(start) is not int
                    or type(end) is not int
                    or not span.start <= start < end <= span.end
                ):
                    break
                safe.append({"segment_id": segment_id, "range": {"start": start, "end": end}})
        details = {"source": source.source.to_dict(), "locations": safe} if len(safe) == required else {}
        return ConversionServiceError(
            "invalid_request",
            exc.code,
            "Correct the source boundary or duplicate anchor, or export the notes separately.",
            details=details,
        )
    if exc.code == "markdown_heading_dependency_ambiguous":
        return ConversionServiceError(
            "invalid_request",
            exc.code,
            "Image link fallback changes its own heading target. Link to a unique explicit heading ID "
            "(for example, {#topic} with #topic), or move the linked image out of the heading.",
        )
    category = "invalid_request"
    if exc.code in {"analysis_digest_mismatch", "binding_source_mismatch", "source_identity_invalid"}:
        category = "conflict"
    elif exc.code in {"markdown_analysis_unavailable", "markdown_template_unavailable"}:
        category = "unavailable"
    elif exc.code in {"markdown_analysis_failed", "markdown_analysis_inconsistent"}:
        category = "internal"
    elif exc.code == "unsupported_numbering":
        category = "unsupported"
    return ConversionServiceError(category, exc.code, "Markdown source, projection or bindings failed validation.")


def analyze_request(
    port: MarkdownAnalysisPort,
    request: ConversionPlanRequest,
    source_path: Path,
    effective: dict[str, Any],
    *,
    expected_sha256: str | None,
    cancellation_check: Callable[[], None] | None,
) -> MarkdownAnalysis:
    """Check the projection, its identity and all bindings before opening any attachment."""
    handle = next(item for item in request.inputs if item.role == "source")
    if not 0 <= handle.size_bytes <= MAX_SOURCE_BYTES:
        raise ConversionServiceError(
            "invalid_request", "source_size_invalid", "Markdown exceeds the source byte limit."
        )
    try:
        if not source_path.is_file():
            raise ConversionServiceError(
                "invalid_request", "input_not_regular_file", "Markdown must be a regular file."
            )
        with source_path.open("rb") as stream:
            data = stream.read(handle.size_bytes + 1)
    except OSError as exc:
        raise ConversionServiceError("security", "input_unreadable", "Cannot read the Markdown input.") from exc

    if len(data) != handle.size_bytes:
        raise ConversionServiceError("conflict", "input_integrity_mismatch", "Markdown changed before analysis.")
    source = None
    try:
        source = decode_source(
            data, input_id=handle.input_id, sha256=handle.sha256, source_segments=request.options["source_segments"]
        )
        analysis = port.analyze(source, options=shared_markdown_options(request), cancellation_check=cancellation_check)
        flags = analysis.extensions.to_dict()
        if (
            analysis.source != source.source
            or analysis.segments != source.segments
            or analysis.consumption.template_id != request.options["template_name"]
            or any(flags[key] != value for key, value in request.options["markdown_extensions"]["input"].items())
        ):
            raise ConversionServiceError(
                "conflict", "analysis_identity_mismatch", "The analysis does not match this request."
            )
        if expected_sha256 is not None and expected_sha256 != analysis.sha256:
            raise ConversionServiceError(
                "conflict", "markdown_analysis_changed", "Markdown analysis changed. Analyze again."
            )
        if request.capability_id == MARKDOWN_BOUND_TO_DOCX_CAPABILITY_ID:
            validate_bindings(
                analysis,
                request.options["resource_bindings"],
                linked_input_ids=(item.input_id for item in request.inputs if item.role == "linked_resource"),
            )
    except MarkdownAnalysisError as exc:
        raise _analysis_error(exc, source) from exc
    effective["markdown_extensions"] = {"input": flags}
    return analysis


def _discard_partial_analysis(path: Path, opened: os.stat_result | None) -> bool:
    """Never follow or remove a replacement at the requested output name."""
    try:
        current = path.lstat()
        if not (opened and opened.st_ino and stat.S_ISREG(current.st_mode) and os.path.samestat(opened, current)):
            return False
        path.unlink()
    except FileNotFoundError:
        return True
    except OSError:
        return False
    return True


def analysis_artifact(task_id: str, staging_root: Path, analysis: MarkdownAnalysis) -> ConversionResult:
    """Return only the canonical private analysis file through normal Bundle commit."""
    payload = analysis.to_bytes()
    path = staging_root / "markdown-resource-requests.json"
    created = False
    opened = None
    try:
        with ExitStack() as handles, path.open("xb") as stream:
            created = True
            opened = os.fstat(stream.fileno())
            if os.name == "posix":
                # Pin the inode through a failing close, even if another writer
                # unlinks and recreates the name before the stream exits.
                handles.callback(os.close, os.dup(stream.fileno()))
            if stream.write(payload) != len(payload):
                raise OSError("Incomplete Markdown analysis write.")
    except OSError as exc:
        error = ConversionServiceError("conversion_failed", "analysis_output_failed", "Cannot stage Markdown analysis.")
        if created and not _discard_partial_analysis(path, opened):
            error.details["staging_cleanup_failed"] = True
        raise error from exc
    artifact = ArtifactManifest(
        artifact_id="analysis",
        kind="primary",
        staging_path=str(path),
        suggested_name=path.name,
        logical_path=path.name,
        media_type=MARKDOWN_RESOURCE_REQUESTS_MEDIA_TYPE,
        is_primary=True,
        size_bytes=len(payload),
        sha256=sha256(payload).hexdigest(),
    )
    return ConversionResult(task_id=task_id, success=True, artifacts=[artifact])
