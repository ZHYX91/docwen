"""Canonical file inspection, validation, and admission decisions.

The suffix is treated as a declaration, never as content evidence. A declared
CSV/TSV parser may resolve neutral text that validates as a single column or
one strict multi-column record; it cannot override distinctive content detected
in another format. Every
application ingress should call :func:`inspect_file` once and carry the result
forward with the request instead of independently guessing a route.
"""

from __future__ import annotations

import hashlib
from collections.abc import Callable
from dataclasses import replace
from pathlib import Path
from typing import Any

from docwen_core.detection._sniffing import (
    ENCRYPTED_OOXML_CONTAINER_FORMAT,
    SUPPORTED_EXTENSION_FORMATS,
    detect_content_format,
    matches_single_column_declaration,
    matches_single_record_delimited_declaration,
)
from docwen_core.detection.ooxml_signature import (
    inspect_ooxml_signature_graph,
    signature_validation_diagnostic,
)
from docwen_core.errors import ValidationError
from docwen_core.formats.categories import get_category, get_media_type
from docwen_core.models.clipboard_document import (
    CLIPBOARD_DOCUMENT_FORMAT,
    load_clipboard_document_bytes,
)
from docwen_core.models.file_inspection import (
    FILE_ADMISSION_ACCEPTANCE_METADATA_KEY,
    FILE_INSPECTION_METADATA_KEY,
    AdmissionDecision,
    ContentDetection,
    DetectionConfidence,
    DetectionMethod,
    FileInspection,
    FormatRelation,
    StructureStatus,
    admission_is_satisfied,
)
from docwen_core.paths import filesystem_path

_SUPPORTED_EXTENSIONS: frozenset[str] = frozenset(SUPPORTED_EXTENSION_FORMATS)
_SUPPORTED_FORMATS: frozenset[str] = frozenset(SUPPORTED_EXTENSION_FORMATS.values())
_TEXT_WORKFLOW_FORMATS: frozenset[str] = frozenset({"txt", "markdown"})
_ZIP_PACKAGE_FORMATS: frozenset[str] = frozenset({"docx", "xlsx", "pptx", "odt", "ods", "ofd", "xps", "epub"})
_ENCRYPTED_OOXML_FORMATS: frozenset[str] = frozenset({"docx", "xlsx", "pptx"})
_FileIdentity = tuple[int, int, int, int, int]
_HASH_CHUNK_SIZE = 1024 * 1024


def _file_identity(stat_result: Any) -> _FileIdentity:
    """Return the stable identity used by inspection and explicit consent."""

    return (
        int(stat_result.st_dev),
        int(stat_result.st_ino),
        int(stat_result.st_ctime_ns),
        int(stat_result.st_mtime_ns),
        int(stat_result.st_size),
    )


def _content_sha256(path: Path, cancel_check: Callable[[], None] | None = None) -> str:
    """Hash the complete content so admission is bound to exact bytes."""

    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(_HASH_CHUNK_SIZE):
            if cancel_check is not None:
                cancel_check()
            digest.update(chunk)
    return digest.hexdigest()


class FileAdmissionError(ValidationError):
    """A frozen inspection cannot legally cross the execution boundary."""

    def __init__(self, inspection: FileInspection) -> None:
        message = inspection.reason_message or inspection.warning_message or "File admission was denied."
        super().__init__(message)
        self.error_type = admission_error_type(inspection)
        self.details = {"file": inspection.file_path, "admission": inspection.to_dict()}


class FileAdmissionPathError(ValidationError):
    """An input path crosses a link or junction before content inspection."""

    error_type = "input_is_link"

    def __init__(self, path: Path) -> None:
        super().__init__("Input must not be a link or junction.")
        self.details = {"file": str(path)}


def _path_traverses_link_or_junction(path: Path) -> bool:
    current = filesystem_path(path.expanduser())
    while True:
        if current.is_symlink():
            return True
        is_junction = getattr(current, "is_junction", None)
        if callable(is_junction) and is_junction():
            return True
        parent = current.parent
        if parent == current:
            return False
        current = parent


def admission_error_type(inspection: FileInspection) -> str:
    """Map a Core admission reason to the stable public error identifier."""

    return {
        "FILE_INPUT_CHANGED": "input_changed_after_plan",
        "FILE_INPUT_FORMAT_MISMATCH": "input_format_mismatch",
        "FILE_EMPTY": "file_empty",
        "FILE_CONTAINER_INVALID": "file_container_invalid",
        "FILE_CONTAINER_UNSUPPORTED": "file_container_unsupported",
        "FILE_CONTAINER_UNRECOGNIZED": "file_container_unrecognized",
        "FILE_CONTENT_UNRECOGNIZED": "file_content_unrecognized",
        "FILE_FORMAT_CONFIRMATION_REQUIRED": "file_format_confirmation_required",
        "UNSUPPORTED_FORMAT": "unsupported_format",
    }.get(inspection.reason_code, "invalid_input")


def _declared_format(extension: str) -> str:
    return SUPPORTED_EXTENSION_FORMATS.get(extension, extension.lstrip(".").lower() or "unknown")


def _workflow_category(detected_format: str, detected_category: str) -> str:
    if detected_format in _TEXT_WORKFLOW_FORMATS:
        return "markdown"
    return detected_category


def _relation(
    *,
    extension: str,
    declared_format: str,
    declared_supported: bool,
    detected_format: str,
    declared_category: str,
    detected_category: str,
) -> FormatRelation:
    if detected_format in {"", "unknown", "zip", "ole"}:
        return FormatRelation.UNVERIFIED
    if not declared_supported:
        return FormatRelation.UNRECOGNIZED_EXTENSION
    if declared_format == detected_format:
        raw_format = extension.lstrip(".").lower()
        return FormatRelation.EXACT_MATCH if raw_format == detected_format else FormatRelation.EQUIVALENT_ALIAS
    if {declared_format, detected_format} <= _TEXT_WORKFLOW_FORMATS:
        return FormatRelation.COMPATIBLE_TEXT
    declared_workflow = _workflow_category(declared_format, declared_category)
    detected_workflow = _workflow_category(detected_format, detected_category)
    if declared_workflow == detected_workflow and detected_workflow != "other":
        return FormatRelation.SAME_FAMILY_MISMATCH
    return FormatRelation.CROSS_FAMILY_MISMATCH


def _warning_payload(
    code: str,
    message: str,
    *,
    declared_format: str,
    detected_format: str,
    relation: FormatRelation,
    decision: AdmissionDecision,
) -> dict[str, object]:
    return {
        "level": "warning",
        "code": code,
        "message": message,
        "details": {
            "declared_format": declared_format,
            "detected_format": detected_format,
            "relation": relation.value,
            "decision": decision.value,
        },
    }


def _decision_for(
    *,
    detection: ContentDetection,
    relation: FormatRelation,
    declared_format: str,
    detected_supported: bool,
) -> tuple[AdmissionDecision, str, str, str, str]:
    """Return decision, warning code/message, and blocking reason code/message."""

    if detection.structure_status is StructureStatus.INVALID:
        code = detection.detail_code or "FILE_CONTAINER_INVALID"
        message = detection.detail_message or "The input container is corrupt or structurally invalid."
        return AdmissionDecision.BLOCK, "", "", code, message

    if detection.format in {"unknown", "ole"} or detection.confidence is DetectionConfidence.UNVERIFIED:
        code = detection.detail_code or "FILE_CONTENT_UNRECOGNIZED"
        message = detection.detail_message or "The input content could not be verified."
        return AdmissionDecision.BLOCK, "", "", code, message

    if detection.format == "zip":
        if declared_format in _ZIP_PACKAGE_FORMATS:
            return (
                AdmissionDecision.BLOCK,
                "",
                "",
                "FILE_CONTAINER_INVALID",
                f"The file is an ordinary ZIP archive, not a valid {declared_format.upper()} package.",
            )
        return (
            AdmissionDecision.BLOCK,
            "",
            "",
            "FILE_CONTAINER_UNSUPPORTED",
            "The ZIP container is not a supported document package.",
        )

    if not detected_supported:
        return (
            AdmissionDecision.BLOCK,
            "",
            "",
            "UNSUPPORTED_FORMAT",
            f"The detected content format ({detection.format}) is not supported.",
        )

    if relation in {FormatRelation.EXACT_MATCH, FormatRelation.EQUIVALENT_ALIAS}:
        return AdmissionDecision.ALLOW, "", "", "", ""

    if relation is FormatRelation.COMPATIBLE_TEXT:
        message = (
            f"File extension ({declared_format}) and detected content ({detection.format}) use the same text workflow."
        )
        return AdmissionDecision.ALLOW_WITH_WARNING, "FILE_FORMAT_COMPATIBLE_TEXT", message, "", ""

    if relation is FormatRelation.SAME_FAMILY_MISMATCH:
        message = f"File extension ({declared_format}) does not match detected content ({detection.format})."
        return AdmissionDecision.ALLOW_WITH_WARNING, "FILE_FORMAT_SAME_FAMILY_MISMATCH", message, "", ""

    if relation is FormatRelation.UNRECOGNIZED_EXTENSION:
        message = (
            f"The filename extension ({declared_format}) is not supported, but the content was detected "
            f"as {detection.format}. Explicit acceptance is required."
        )
        return (
            AdmissionDecision.REQUIRE_EXPLICIT_ACCEPTANCE,
            "FILE_EXTENSION_UNSUPPORTED",
            message,
            "FILE_FORMAT_CONFIRMATION_REQUIRED",
            message,
        )

    message = (
        f"File extension ({declared_format}) declares a different file family than the detected "
        f"content ({detection.format}). Explicit acceptance is required."
    )
    return (
        AdmissionDecision.REQUIRE_EXPLICIT_ACCEPTANCE,
        "FILE_FORMAT_CROSS_FAMILY_MISMATCH",
        message,
        "FILE_FORMAT_CONFIRMATION_REQUIRED",
        message,
    )


def inspect_file(file_path: str, *, cancel_check: Callable[[], None] | None = None) -> FileInspection:
    """Inspect one file and return the canonical admission result."""

    resolved = str(Path(file_path).expanduser().resolve(strict=False))
    public_path = Path(resolved)
    io_path = filesystem_path(public_path)
    if not io_path.is_file():
        raise FileNotFoundError(f"File not found: {file_path}")

    stat_before = io_path.stat()
    size_bytes = stat_before.st_size
    stat_key = _file_identity(stat_before)
    extension = public_path.suffix.lower()
    declared_format = _declared_format(extension)
    declared_category = get_category(declared_format)
    declared_supported = extension in _SUPPORTED_EXTENSIONS
    detection = detect_content_format(str(io_path))
    if detection.format == "txt" and (
        matches_single_column_declaration(str(io_path), declared_format)
        or matches_single_record_delimited_declaration(str(io_path), declared_format)
    ):
        detection = replace(detection, format=declared_format, confidence=DetectionConfidence.PROBABLE)
    encrypted_ooxml_container = detection.format == ENCRYPTED_OOXML_CONTAINER_FORMAT
    if encrypted_ooxml_container and declared_format in _ENCRYPTED_OOXML_FORMATS:
        detection = replace(detection, format=declared_format)
    detected_format = detection.format
    detected_category = get_category(detected_format)
    workflow_category = _workflow_category(detected_format, detected_category)
    detected_supported = detected_format in _SUPPORTED_FORMATS
    content_sha256 = _content_sha256(io_path, cancel_check)
    relation = _relation(
        extension=extension,
        declared_format=declared_format,
        declared_supported=declared_supported,
        detected_format=detected_format,
        declared_category=declared_category,
        detected_category=detected_category,
    )
    decision, warning_code, warning_message, reason_code, reason_message = _decision_for(
        detection=detection,
        relation=relation,
        declared_format=declared_format,
        detected_supported=detected_supported,
    )

    signature_info = inspect_ooxml_signature_graph(
        str(io_path),
        actual_format=ENCRYPTED_OOXML_CONTAINER_FORMAT if encrypted_ooxml_container else detected_format,
    )
    stat_after = io_path.stat()
    if _file_identity(stat_after) != stat_key:
        raise OSError(f"File changed while it was being inspected: {file_path}")
    signature_diagnostic = signature_validation_diagnostic(signature_info)
    warnings: list[dict[str, object]] = []
    if warning_code:
        warnings.append(
            _warning_payload(
                warning_code,
                warning_message,
                declared_format=declared_format,
                detected_format=detected_format,
                relation=relation,
                decision=decision,
            )
        )
    if signature_diagnostic is not None:
        warnings.append(signature_diagnostic.to_dict())

    warning_parts: list[str] = []
    for item in warnings:
        message = str(item.get("message", "")).strip()
        if not message:
            continue
        code = str(item.get("code", "")).strip()
        warning_parts.append(f"[{code}] {message}" if code else message)
    combined_warning = " ".join(warning_parts)
    inspection = FileInspection(
        file_path=resolved,
        size_bytes=size_bytes,
        mtime_ns=stat_after.st_mtime_ns,
        extension=extension,
        declared_format=declared_format,
        declared_category=declared_category,
        detected_format=detected_format,
        detected_category=detected_category,
        workflow_category=workflow_category,
        detection_method=detection.method,
        confidence=detection.confidence,
        structure_status=detection.structure_status,
        relation=relation,
        decision=decision,
        declared_supported=declared_supported,
        detected_supported=detected_supported,
        warning_code=warning_code,
        warning_message=combined_warning,
        reason_code=reason_code,
        reason_message=reason_message,
        warnings=tuple(warnings),
        ooxml_signature=signature_info.to_dict(),
        device_id=stat_after.st_dev,
        inode=stat_after.st_ino,
        ctime_ns=stat_after.st_ctime_ns,
        content_sha256=content_sha256,
    )
    return inspection


def inspect_utf8_markdown_snapshot(
    file_path: str,
    *,
    cancel_check: Callable[[], None] | None = None,
) -> FileInspection:
    """Inspect an explicitly synthetic UTF-8 Markdown snapshot.

    This is a narrow producer contract for text already supplied by a user as
    plain clipboard text. It does not alter generic content sniffing. The
    backing file must still be a regular .md file, decode completely as UTF-8,
    contain non-whitespace text, and retain the same filesystem identity
    throughout validation.
    """

    inspection = inspect_file(file_path, cancel_check=cancel_check)
    if inspection.declared_format != "markdown":
        raise ValueError("Synthetic Markdown snapshots require a .md declaration.")

    io_path = filesystem_path(Path(inspection.file_path))
    expected_identity = (
        inspection.device_id,
        inspection.inode,
        inspection.ctime_ns,
        inspection.mtime_ns,
        inspection.size_bytes,
    )
    has_content = False
    with io_path.open("r", encoding="utf-8", errors="strict", newline="") as stream:
        while chunk := stream.read(_HASH_CHUNK_SIZE):
            if cancel_check is not None:
                cancel_check()
            if not chunk.isspace():
                has_content = True
    if not has_content:
        raise ValueError("Synthetic Markdown snapshot must contain non-whitespace text.")
    if _file_identity(io_path.stat()) != expected_identity:
        raise OSError(f"File changed while it was being inspected: {file_path}")

    return replace(
        inspection,
        detected_format="markdown",
        detected_category=get_category("markdown"),
        workflow_category="markdown",
        detection_method=DetectionMethod.SYNTHETIC_MARKDOWN,
        confidence=DetectionConfidence.CERTAIN,
        structure_status=StructureStatus.NOT_APPLICABLE,
        relation=FormatRelation.EXACT_MATCH,
        decision=AdmissionDecision.ALLOW,
        detected_supported=True,
        warning_code="",
        warning_message="",
        reason_code="",
        reason_message="",
        warnings=(),
    )


def inspect_structured_clipboard_snapshot(
    file_path: str,
    *,
    cancel_check: Callable[[], None] | None = None,
) -> FileInspection:
    """Validate one managed recursive clipboard-document snapshot.

    Generic inspection never calls this function. The GUI producer must opt in
    explicitly, so ordinary JSON or text files cannot acquire this format.
    """

    resolved = str(Path(file_path).expanduser().resolve(strict=False))
    public_path = Path(resolved)
    io_path = filesystem_path(public_path)
    if not io_path.is_file():
        raise FileNotFoundError(f"File not found: {file_path}")
    stat_before = io_path.stat()
    identity = _file_identity(stat_before)
    digest = hashlib.sha256()
    payload = bytearray()
    with io_path.open("rb") as stream:
        while chunk := stream.read(_HASH_CHUNK_SIZE):
            if cancel_check is not None:
                cancel_check()
            digest.update(chunk)
            payload.extend(chunk)
    load_clipboard_document_bytes(bytes(payload))
    stat_after = io_path.stat()
    if _file_identity(stat_after) != identity:
        raise OSError(f"File changed while it was being inspected: {file_path}")
    category = get_category(CLIPBOARD_DOCUMENT_FORMAT)
    return FileInspection(
        file_path=resolved,
        size_bytes=stat_after.st_size,
        mtime_ns=stat_after.st_mtime_ns,
        extension=public_path.suffix.lower(),
        declared_format=CLIPBOARD_DOCUMENT_FORMAT,
        declared_category=category,
        detected_format=CLIPBOARD_DOCUMENT_FORMAT,
        detected_category=category,
        workflow_category=category,
        detection_method=DetectionMethod.STRUCTURED_CLIPBOARD,
        confidence=DetectionConfidence.CERTAIN,
        structure_status=StructureStatus.VALID,
        relation=FormatRelation.EXACT_MATCH,
        decision=AdmissionDecision.ALLOW,
        declared_supported=True,
        detected_supported=True,
        device_id=stat_after.st_dev,
        inode=stat_after.st_ino,
        ctime_ns=stat_after.st_ctime_ns,
        content_sha256=digest.hexdigest(),
    )


def reinspect_frozen_file(
    file_path: str,
    frozen: FileInspection,
    *,
    cancel_check: Callable[[], None] | None = None,
) -> FileInspection:
    """Repeat the inspection method represented by one frozen ingress fact.

    Generic files keep the canonical content-first inspector. Explicit managed
    clipboard Markdown snapshots keep their narrow UTF-8 Markdown producer
    contract. Callers remain responsible for comparing the complete returned
    fact with the frozen fact when exact identity is required.
    """

    if frozen.detection_method is DetectionMethod.SYNTHETIC_MARKDOWN:
        return inspect_utf8_markdown_snapshot(file_path, cancel_check=cancel_check)
    if frozen.detection_method is DetectionMethod.STRUCTURED_CLIPBOARD:
        return inspect_structured_clipboard_snapshot(file_path, cancel_check=cancel_check)
    return inspect_file(file_path, cancel_check=cancel_check)


def has_supported_filename_declaration(file_path: str) -> bool:
    """Return whether the filename declaration is accepted by file pickers.

    This is deliberately a declaration-layer query. It does not inspect the
    file and must never be used as execution-admission evidence.
    """

    extension = Path(file_path).suffix.lower()
    return not extension or extension in _SUPPORTED_EXTENSIONS


def _inspect_bound_markdown(file_path: str, metadata: dict[str, Any]) -> FileInspection:
    """The typed source is declared Markdown, including empty and suffixless snapshots."""
    from docwen_core.markdown_analysis import MAX_SOURCE_BYTES, MarkdownAnalysisError, decode_source

    path = filesystem_path(Path(file_path))
    options = metadata.get("markdown_analysis_options")
    if not isinstance(options, dict) or not path.is_file():
        raise MarkdownAnalysisError("source_identity_invalid")
    before = path.stat()
    if before.st_size != metadata.get("machine_input_size_bytes") or before.st_size > MAX_SOURCE_BYTES:
        raise MarkdownAnalysisError("source_size_invalid")
    with path.open("rb") as stream:
        data = stream.read(before.st_size + 1)
    if len(data) != before.st_size or _file_identity(path.stat()) != _file_identity(before):
        raise MarkdownAnalysisError("source_identity_invalid")
    source = decode_source(
        data,
        input_id=metadata.get("machine_input_id", ""),
        sha256=metadata.get("machine_input_sha256", ""),
        source_segments=options.get("source_segments"),
    )
    category = get_category("markdown")
    return FileInspection(
        file_path=file_path,
        size_bytes=before.st_size,
        mtime_ns=before.st_mtime_ns,
        extension=path.suffix.lower(),
        declared_format="markdown",
        declared_category=category,
        detected_format="markdown",
        detected_category=category,
        workflow_category=category,
        detection_method=DetectionMethod.SYNTHETIC_MARKDOWN,
        confidence=DetectionConfidence.CERTAIN,
        structure_status=StructureStatus.NOT_APPLICABLE,
        relation=FormatRelation.EXACT_MATCH,
        decision=AdmissionDecision.ALLOW,
        declared_supported=True,
        detected_supported=True,
        device_id=before.st_dev,
        inode=before.st_ino,
        ctime_ns=before.st_ctime_ns,
        content_sha256=source.source.sha256,
    )


def require_source_identity(inspection: FileInspection, *, category: str, media_type: str) -> str:
    """Keep a contracted source on its admitted route, including concrete aggregate members."""
    if not admission_is_satisfied(inspection, {}):
        raise FileAdmissionError(inspection)
    detected = inspection.detected_format
    if inspection.workflow_category == category:
        # The registry maps equivalent spellings (jpg/jpeg, tif/tiff, htm/html)
        # to one media type. An image merge still binds each member separately.
        if get_media_type(detected) == media_type:
            return detected
        if media_type == "text/markdown" and detected == "txt":
            # Plain paragraphs are valid Markdown without markup.
            return "markdown"
        if media_type == get_media_type("wps") and inspection.declared_format == "wps" and detected == "doc":
            # Binary WPS Writer files share the Word OLE signature and the
            # same .doc protective copy and DOCX bridge. Keep the WPS step.
            return "wps"
    raise FileAdmissionError(
        replace(
            inspection,
            decision=AdmissionDecision.BLOCK,
            reason_code="FILE_INPUT_FORMAT_MISMATCH",
            reason_message="Detected source format does not match the selected input media type.",
        )
    )


def enforce_file_admission(request: Any) -> Any:
    """Enforce current content-derived facts before runtime execution.

    A missing, stale, or path-mismatched inspection is rebuilt from the actual
    input file.  Explicit acceptance is bound to that exact path/stat snapshot,
    so replacing a file after confirmation can never reuse the old consent.
    """

    refs = []
    changed = False
    for ref in request.input_refs:
        if ref.input_role != "source":
            refs.append(ref)
            continue
        metadata = dict(ref.metadata)
        raw = metadata.get(FILE_INSPECTION_METADATA_KEY)
        lexical_path = Path(ref.path)
        if _path_traverses_link_or_junction(lexical_path):
            raise FileAdmissionPathError(lexical_path)
        current_path = str(lexical_path.expanduser().resolve(strict=False))
        synthetic_markdown = (
            isinstance(raw, dict) and raw.get("detection_method") == DetectionMethod.SYNTHETIC_MARKDOWN.value
        )
        structured_clipboard = (
            isinstance(raw, dict) and raw.get("detection_method") == DetectionMethod.STRUCTURED_CLIPBOARD.value
        )
        if (
            "markdown_analysis_sha256" in metadata
            and "resource_bindings" in request.options
            and request.target_format == "docx"
            and not request.action_name
            and ref.format == "markdown"
            and ref.input_kind == "document"
            and ref.media_type == "text/markdown"
        ):
            inspection = _inspect_bound_markdown(current_path, metadata)
        elif synthetic_markdown:
            inspection = inspect_utf8_markdown_snapshot(current_path)
        elif structured_clipboard:
            inspection = inspect_structured_clipboard_snapshot(current_path)
        else:
            inspection = inspect_file(current_path)
        canonical_fact = inspection.to_dict()
        if (synthetic_markdown or structured_clipboard) and raw != canonical_fact:
            raise FileAdmissionError(
                replace(
                    inspection,
                    decision=AdmissionDecision.BLOCK,
                    reason_code="FILE_SYNTHETIC_INPUT_CHANGED",
                    reason_message="Managed synthetic snapshot changed after admission.",
                )
            )
        if not isinstance(raw, dict) or raw != canonical_fact:
            metadata[FILE_INSPECTION_METADATA_KEY] = canonical_fact
            metadata.pop(FILE_ADMISSION_ACCEPTANCE_METADATA_KEY, None)
            changed = True

        normalized_category = inspection.workflow_category
        normalized_format = inspection.detected_format
        if "machine_input_sha256" in metadata:
            normalized_format = require_source_identity(inspection, category=ref.category, media_type=ref.media_type)
            if inspection.content_sha256 != metadata["machine_input_sha256"]:
                raise FileAdmissionError(
                    replace(
                        inspection,
                        decision=AdmissionDecision.BLOCK,
                        reason_code="FILE_INPUT_CHANGED",
                        reason_message="Source changed since planning.",
                    )
                )
        elif not admission_is_satisfied(inspection, metadata):
            raise FileAdmissionError(inspection)
        normalized_media_type = get_media_type(normalized_format)
        if (
            ref.category == normalized_category
            and ref.format == normalized_format
            and ref.media_type == normalized_media_type
            and metadata == ref.metadata
        ):
            refs.append(ref)
            continue
        refs.append(
            replace(
                ref,
                format=normalized_format,
                category=normalized_category,
                media_type=normalized_media_type,
                metadata=metadata,
            )
        )
        changed = True
    return replace(request, input_refs=refs) if changed else request


__all__ = [
    "FileAdmissionError",
    "FileAdmissionPathError",
    "admission_error_type",
    "enforce_file_admission",
    "has_supported_filename_declaration",
    "inspect_file",
    "inspect_structured_clipboard_snapshot",
    "inspect_utf8_markdown_snapshot",
    "reinspect_frozen_file",
    "require_source_identity",
]
