"""MdToDocxConverter — converts Markdown to DOCX using template-driven pipeline.

Five-stage pipeline:
1. **YAML** — extract YAML front matter from markdown content
2. **Parse** — parse cleaned body with extended mistune parser
3. **Template** — resolve/load template, locate placeholders, extract body font
4. **Render & Fill** — render AST to paragraphs via ``MdToDocxRenderer``,
   then inject into template via ``fill_template``
5. **Post** — save DOCX, write notes + numbering parts
"""

from __future__ import annotations

import re
import secrets
import time
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Any

from docwen_core.docx_semantics import DocxSemanticRenderer
from docwen_core.docx_semantics_v3 import (
    CaptionStyleBindingV3,
    DocxSemanticsV3Error,
    DocxSemanticsV3Session,
)
from docwen_core.errors import CancellationRequested, ExternalProcessCleanupUnconfirmed
from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links import (
    DeclaredResourceResolver,
    process_markdown_links,
    reject_declared_input_link_lookups,
)
from docwen_core.links.missing_references import missing_image_references
from docwen_core.markdown_extensions import MarkdownExtensions, resolve_markdown_extensions
from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.models.artifact import (
    ARTIFACT_KIND_PRIMARY,
    ArtifactManifest,
)
from docwen_core.models.result import (
    ConversionDiagnostic,
    ConversionErrorInfo,
    ConversionMetrics,
    ConversionResult,
    DiagnosticRange,
    DiagnosticSource,
)
from docwen_core.models.semantic_document import (
    SemanticBibliographyFragment,
    SemanticDocumentValidationError,
)
from docwen_core.text.heading_merge import (
    DEFAULT_HEADING_MERGE_PUNCTUATION,
    normalize_heading_merge_punctuation,
)
from docwen_core.text.heading_numbering import (
    HeadingFormatter,
    NumberingSchemeResolutionError,
    resolve_heading_numbering_scheme,
)
from docwen_plugin_markdown.ast_transforms import annotate_ast_with_merges, split_plain_paragraph_lines
from docwen_plugin_markdown.common_utils import (
    add_md_numbering,
    conversion_error_text,
    has_synthetic_source,
    link_source_path,
    read_input_markdown,
    remove_md_numbering,
)
from docwen_plugin_markdown.document_semantics import SemanticDiagnostic, annotate_table_semantics
from docwen_plugin_markdown.document_semantics_v3 import DIAGNOSTIC_EVIDENCE_SCHEMA
from docwen_plugin_markdown.gongwen_fields import GongwenFieldPlacementError
from docwen_plugin_markdown.mistune_extensions import parse_markdown_text
from docwen_plugin_markdown.navigation_links import DocxNavigationLinks
from docwen_plugin_markdown.preprocessor import (
    materialize_image_placeholders,
    restore_authored_image_nodes,
)
from docwen_plugin_markdown.renderer import MdToDocxRenderer
from docwen_plugin_markdown.resolved_conversion_v4 import claims_resolved_v4_inputs
from docwen_plugin_markdown.runtime_semantics_v3 import (
    RuntimeSemanticsV3InvariantError,
    RuntimeSemanticsV3Unsupported,
    apply_runtime_semantics_v3,
    prepare_runtime_semantics_v3,
)
from docwen_plugin_markdown.template_errors import TemplatePackageError
from docwen_plugin_markdown.template_filler import fill_template
from docwen_plugin_markdown.template_policy import (
    template_attachment_alignment,
    template_gongwen_fields_enabled,
    template_list_separator,
)
from docwen_plugin_markdown.template_utils import (
    body_content_extent,
    extract_body_font,
    extract_body_paragraph_format,
    extract_body_run_format,
    extract_body_style,
    find_body_placeholder,
    resolve_template,
)
from docwen_plugin_markdown.to_docx.analysis import load_snapshot
from docwen_plugin_markdown.to_docx.bibliography import (
    BibliographyConversionError,
    load_bibliography_resource,
    prepare_bibliography_anchor,
    validate_bibliography_placement,
)
from docwen_plugin_markdown.to_docx.bound import BoundMarkdown
from docwen_plugin_markdown.to_docx.consumption import (
    config_value as _config_value,
)
from docwen_plugin_markdown.to_docx.consumption import (
    fill_title,
    heading_policy,
    merge_mode,
    template_fields,
    template_has_body,
)
from docwen_plugin_markdown.to_docx.consumption import (
    option_or_config as _option_or_config,
)
from docwen_plugin_markdown.to_docx.consumption import (
    request_link_config as _request_link_config,
)
from docwen_plugin_markdown.to_docx.managed_styles import (
    ManagedStyleCompletionError,
    ManagedStyleConflict,
    complete_managed_styles,
    validate_managed_style_package,
)
from docwen_plugin_markdown.to_docx.notes import (
    NoteContext,
    NoteWritebackError,
    extract_notes_from_ast,
    normalize_note_syntax,
    prepare_note_context_for_document,
    write_notes_to_docx,
)
from docwen_plugin_markdown.to_docx.numbering_comments import (
    NumberingProvenance,
    annotate_native_numbering,
    annotate_numbering_prefixes,
)
from docwen_plugin_markdown.to_docx.sections import SectionBreakContext
from docwen_plugin_markdown.yaml_links import YamlLinkProjection
from docwen_plugin_markdown.yaml_processor import (
    BODY_PLACEHOLDER_ALIASES,
    TITLE_PLACEHOLDER_ALIASES,
    extract_yaml_front_matter,
)

if TYPE_CHECKING:
    from docx.document import Document

    from docwen_core.models.file_ref import FileRef
    from docwen_core.protocols.execution_context import DocumentStyleConverterContext
    from docwen_plugin_markdown.to_docx.consumption import HeadingPolicy
    from docwen_plugin_markdown.to_docx.heading_numbering import HeadingNumberingTargets

# ── Media types ─────────────────────────────────────────────────────────
MEDIA_TYPE_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

# ── Built-in table style names ─────────────────────────────────────────
# These are the Word built-in style IDs. Localised display names in the
# Word UI may differ, but python-docx resolves style IDs case-insensitively.
_BUILTIN_STYLE_NAME = "Table Grid"
_MISSING = object()


def _request_heading_merge_punctuation(options: dict[str, object], config: object) -> frozenset[str]:
    """Resolve the editable punctuation string from this request snapshot."""

    raw = options.get("heading_merge_punctuation", _MISSING)
    if raw is _MISSING or raw is None:
        raw = _config_value(
            config,
            "conversion.md_to_docx.heading_merge_punctuation",
            DEFAULT_HEADING_MERGE_PUNCTUATION,
        )
    return normalize_heading_merge_punctuation(raw)


def _no_direct_heading_number(_title: str, _level: int) -> str:
    return ""


def _direct_heading_number_provider(
    scheme_config: dict[str, dict[str, str]],
    *,
    supported_levels: set[int] | None = None,
) -> Callable[[str, int], str]:
    """Return a stateful provider matching the selected heading scheme."""

    formatter = HeadingFormatter(scheme_config)

    def provide(title: str, level: int) -> str:
        formatted = formatter.format_heading(title, level)
        if supported_levels is not None and level not in supported_levels:
            return ""
        if formatted == title:
            return ""
        if title and formatted.endswith(title):
            return formatted[: -len(title)].rstrip()
        return formatted.rstrip()

    return provide


def _resolve_body_formatting_mode(options: dict[str, object], config: object) -> str:
    raw = options.get("formatting_mode", _MISSING)
    if raw is _MISSING or raw is None or str(raw).strip() == "":
        raw = _config_value(config, "conversion.md_to_docx.formatting_mode", "full")
    value = str(raw or "full").strip().lower()
    if value in {"full", "minimal", "keep"}:
        return value
    if value == "remove":
        return "minimal"
    if value == "apply":
        return "full"
    return "full"


def _resolve_horizontal_rule_actions(config: object) -> dict[str, str]:
    enabled = _config_value(config, "conversion.horizontal_rule.enabled", True)
    if enabled is False or str(enabled).strip().lower() == "false":
        return {
            "dash": "ignore",
            "asterisk": "ignore",
            "underscore": "ignore",
        }

    allowed = {
        "page_break",
        "section_break",
        "horizontal_rule_1",
        "horizontal_rule_2",
        "horizontal_rule_3",
        "ignore",
    }

    def read(marker_key: str, default: str) -> str:
        raw = _config_value(config, f"conversion.horizontal_rule.md_to_docx.{marker_key}", default)
        value = str(raw or default).strip()
        return value if value in allowed else default

    return {
        "dash": read("dash", "page_break"),
        "asterisk": read("asterisk", "section_break"),
        "underscore": read("underscore", "horizontal_rule_1"),
    }


def _resolve_table_style_name(
    mode: str,
    builtin_key: str,
    custom_name: str,
) -> str:
    """Resolve a table style name from config-driven options.

    Args:
        mode: ``"builtin"`` or ``"custom"``.
        builtin_key: ``"three_line_table"`` or ``"table_grid"``.
        custom_name: User-specified style name (used when mode is ``"custom"``).

    Returns:
        A Word style name string.
    """
    if mode == "custom" and custom_name:
        return custom_name
    if _normalize_table_style_key(builtin_key) == "three_line_table":
        return "Three Line Table"
    # Default / fallback to builtin
    return _BUILTIN_STYLE_NAME


def _normalize_table_style_key(builtin_key: str) -> str:
    value = str(builtin_key or "").strip().lower()
    if value in {"three_line_table", "table_grid"}:
        return value
    return "three_line_table"


def _resolve_quote_style_levels(config: object) -> dict[int, int]:
    """Resolve configured ``quote_N`` style keys to semantic levels.

    Display names stay owned by the localized DOCX template.  The document
    config only maps Markdown depth to stable semantic keys, so the plugin can
    consume that mapping without importing runtime i18n resources.
    """
    result: dict[int, int] = {}
    for depth in range(1, 10):
        default = f"quote_{depth}"
        raw = _config_value(
            config,
            f"document.style.quote.md_to_docx.level_{depth}_style_key",
            default,
        )
        match = re.fullmatch(r"quote_([1-9])", str(raw or "").strip().lower())
        result[depth] = int(match.group(1)) if match else depth
    return result


def _resolve_template_style_keys(config: object) -> dict[str, str]:
    """Consume stable code/formula style keys without localized names."""
    paths = {
        "inline_code": "document.style.code.md_to_docx.inline_code_style_key",
        "code_block": "document.style.code.md_to_docx.code_block_style_key",
        "inline_formula": "document.style.formula.md_to_docx.inline_formula_style_key",
        "formula_block": "document.style.formula.md_to_docx.formula_block_style_key",
    }
    return {
        semantic: str(_config_value(config, path, semantic) or semantic).strip().lower()
        for semantic, path in paths.items()
    }


def _inject_docx_metadata(doc: Document, yaml_dict: dict[str, object]) -> None:
    """Write YAML title/subject through python-docx core properties.

    Mutating the loaded template before its first save preserves the template's
    namespace map.  Rewriting ``docProps/core.xml`` with ``ElementTree`` after
    save can rename the ``dcterms`` element prefix while leaving lexical QName
    values such as ``xsi:type=\"dcterms:W3CDTF\"`` unchanged.  Microsoft Word
    treats that undeclared QName prefix as a corrupt DOCX even though WPS opens
    it permissively.
    """
    title = (
        yaml_dict.get("标题")
        or yaml_dict.get("title")
        or next(
            (yaml_dict.get(key) for key in sorted(TITLE_PLACEHOLDER_ALIASES) if yaml_dict.get(key)),
            "",
        )
    )
    if isinstance(title, list):
        title = title[0] if title else ""
    title = str(title).strip()

    subtitle = yaml_dict.get("副标题") or yaml_dict.get("subtitle") or ""
    if isinstance(subtitle, list):
        subtitle = subtitle[0] if subtitle else ""
    subtitle = str(subtitle).strip()

    if not title and not subtitle:
        return

    if title:
        doc.core_properties.title = title
    if subtitle:
        doc.core_properties.subject = subtitle


def _numbering_resolution_failure(
    task_id: str,
    started_at: float,
    error: NumberingSchemeResolutionError,
) -> ConversionResult:
    return ConversionResult(
        task_id=task_id,
        success=False,
        error=ConversionErrorInfo(
            error_type=error.error_type,
            message=str(error),
            diagnostic_code=error.diagnostic_code,
        ),
        diagnostics=[
            ConversionDiagnostic(
                level="error",
                message=str(error),
                code=error.diagnostic_code,
            )
        ],
        metrics=ConversionMetrics(duration_ms=(time.monotonic() - started_at) * 1000.0),
    )


def _bibliography_failure(
    task_id: str,
    started_at: float,
    error: BibliographyConversionError,
) -> ConversionResult:
    return ConversionResult(
        task_id=task_id,
        success=False,
        error=ConversionErrorInfo(
            error_type=error.error_type,
            message=str(error),
            diagnostic_code=error.diagnostic_code,
        ),
        diagnostics=[
            ConversionDiagnostic(
                level="error",
                message=str(error),
                code=error.diagnostic_code,
            )
        ],
        metrics=ConversionMetrics(duration_ms=(time.monotonic() - started_at) * 1000.0),
    )


def _note_failure(
    task_id: str,
    started_at: float,
    error: NoteWritebackError,
    *,
    output_path: str | None = None,
    numbering_provenance: NumberingProvenance | None = None,
) -> ConversionResult:
    if output_path is not None:
        Path(output_path).unlink(missing_ok=True)
    message = numbering_provenance.strip_markers(str(error)) if numbering_provenance is not None else str(error)
    return ConversionResult(
        task_id=task_id,
        success=False,
        error=ConversionErrorInfo(
            error_type=error.error_type,
            message=message,
            diagnostic_code=error.diagnostic_code,
        ),
        diagnostics=[
            ConversionDiagnostic(
                level="error",
                message=message,
                code=error.diagnostic_code,
            )
        ],
        metrics=ConversionMetrics(duration_ms=(time.monotonic() - started_at) * 1000.0),
    )


def _success_diagnostics(
    *,
    semantic_v3_diagnostics: Iterable[dict[str, Any]],
    semantic_diagnostics: Iterable[SemanticDiagnostic],
    style_conflicts: Iterable[ManagedStyleConflict],
    renderer: MdToDocxRenderer | None,
    messages: Mapping[str, str],
    include_source_content: bool,
    missing_embedded_sources: bool,
    unanchored_number_comments: int,
    approximate_warning: str | None,
    deferred_note_references: int,
) -> list[ConversionDiagnostic]:
    """Assemble successful conversion notices without widening transaction flow."""
    diagnostics = [
        ConversionDiagnostic(
            level="info",
            message="MD→DOCX conversion successful",
            code="MD2DOCX-OK",
        )
    ]
    diagnostics[0:0] = [_semantic_v3_diagnostic(item) for item in semantic_v3_diagnostics]
    diagnostics[0:0] = [
        ConversionDiagnostic(
            level=item.level,
            message=item.message,
            code=item.code,
        )
        for item in semantic_diagnostics
    ]
    diagnostics[0:0] = [
        ConversionDiagnostic(
            level="warning",
            message=item.message,
            code=item.code,
            location=(
                f"style:{item.semantic_key};requested:{item.requested_style_id};resolved:{item.resolved_style_id}"
            ),
        )
        for item in style_conflicts
    ]
    _append_renderer_diagnostics(diagnostics, renderer, messages, include_source_content=include_source_content)
    if missing_embedded_sources:
        diagnostics.append(
            ConversionDiagnostic(
                level="warning",
                code="MD2DOCX-EMBED-SOURCE-MISSING",
                message=(
                    "Some embedded files or images could not be found. "
                    "Check the source links and the selected missing-file fallback."
                ),
            )
        )
    if unanchored_number_comments:
        diagnostics.append(
            ConversionDiagnostic(
                level="warning",
                code="MD2DOCX-NUMBERING-COMMENTS-UNANCHORED",
                message=(
                    "Some added heading numbers could not be isolated as text in this scheme. "
                    "Their review comments were skipped; the heading content was preserved."
                ),
            )
        )
    if approximate_warning:
        diagnostics.insert(
            0,
            ConversionDiagnostic(
                level="warning",
                message=approximate_warning,
                code="MD2DOCX-NUMBERING-APPROXIMATE",
            ),
        )

    if deferred_note_references:
        diagnostics.insert(
            0,
            ConversionDiagnostic(
                level="warning",
                code="MD2DOCX-NOTE-FIELD-UPDATE-REQUIRED",
                message=(
                    f"{deferred_note_references} repeated note reference(s) require the document editor to "
                    "calculate their numbering. A ? mark is shown until fields are updated; "
                    "update fields in Word after pagination and before printing or PDF export."
                ),
            ),
        )

    return diagnostics


def _append_renderer_diagnostics(
    diagnostics: list[ConversionDiagnostic],
    renderer: MdToDocxRenderer | None,
    messages: Mapping[str, str],
    *,
    include_source_content: bool,
) -> None:
    """Compose loss notices outside the conversion transaction's control flow."""
    if renderer is None:
        return
    diagnostics[0:0] = [
        ConversionDiagnostic(level="warning", message=message, code=code) for code, message in renderer.warnings
    ]
    diagnostics[0:0] = [
        loss.to_diagnostic(messages, include_source_content=include_source_content) for loss in renderer.losses.records
    ]
    summary = renderer.losses.summary(messages, annotated_count=renderer.loss_comments_added)
    if summary is not None:
        diagnostics.append(summary)


def _semantic_v3_diagnostic(item: dict[str, Any]) -> ConversionDiagnostic:
    payload = dict(item)
    payload["level"] = payload.pop("severity")
    return ConversionDiagnostic.from_dict(payload)


def _semantic_v3_failure(
    task_id: str,
    started_at: float,
    message: str,
    diagnostics: list[ConversionDiagnostic],
    *,
    input_bytes: int = 0,
    output_path: str | None = None,
) -> ConversionResult:
    if output_path is not None:
        Path(output_path).unlink(missing_ok=True)
    code = diagnostics[0].code if diagnostics else "MD2DOCX-SEMANTICS-V3-UNSUPPORTED"
    return ConversionResult(
        task_id=task_id,
        success=False,
        error=ConversionErrorInfo(
            error_type="invalid_document_semantics",
            message=message,
            diagnostic_code=code,
        ),
        diagnostics=diagnostics
        or [
            ConversionDiagnostic(
                level="error",
                message=message,
                code=code,
            )
        ],
        metrics=ConversionMetrics(
            duration_ms=(time.monotonic() - started_at) * 1000.0,
            input_bytes=input_bytes,
        ),
    )


def _semantic_v3_internal_failure(
    task_id: str,
    started_at: float,
    technical_message: str,
    *,
    input_bytes: int = 0,
) -> ConversionResult:
    code = "MD2DOCX-SEMANTICS-V3-INTERNAL"
    return ConversionResult(
        task_id=task_id,
        success=False,
        error=ConversionErrorInfo(
            error_type="internal",
            message="DocWen encountered an internal Markdown processing error. The source file was not modified.",
            diagnostic_code=code,
        ),
        diagnostics=[
            ConversionDiagnostic(
                level="error",
                message=technical_message,
                code=code,
            )
        ],
        metrics=ConversionMetrics(
            duration_ms=(time.monotonic() - started_at) * 1000.0,
            input_bytes=input_bytes,
        ),
    )


def _semantic_v3_package_diagnostic(message: str) -> ConversionDiagnostic:
    return ConversionDiagnostic(
        level="error",
        message=message,
        code="MD2DOCX-SEMANTICS-V3-PACKAGE-PROOF",
    )


def _save_rendered_document(
    doc: Document,
    output_path: str,
    renderer: MdToDocxRenderer | None,
    *,
    native_headings: bool,
) -> HeadingNumberingTargets | None:
    """Capture generated heading identities at the final document-save boundary."""
    targets = None
    if renderer is not None:
        renderer.finalize_loss_comments()
        if native_headings:
            from docwen_plugin_markdown.to_docx.heading_numbering import capture_heading_numbering_targets

            targets = capture_heading_numbering_targets(
                doc, renderer.generated_headings, list_numbering=renderer.list_numbering
            )
    doc.save(output_path)
    return targets


def _prepare_source_body(
    source: str,
    link_config: LinkRuntimeConfig,
    extensions: MarkdownExtensions,
    *,
    render_body: bool,
    declared_inputs: bool,
    projection: MarkdownProjection | None = None,
    navigation_links: DocxNavigationLinks | None = None,
    cancellation_check: Callable[[], None],
) -> tuple[dict[str, Any], str, DocxNavigationLinks]:
    # Consume only the document signature. A BOM after YAML belongs to the body.
    render_source = source.removeprefix("\ufeff")
    yaml_dict, md_body = extract_yaml_front_matter(render_source)
    cancellation_check()
    # Declared resources cannot expand another Markdown document into the body.
    navigation_links = navigation_links or DocxNavigationLinks(
        link_config, allow_implicit=declared_inputs or "![[" not in md_body
    )
    if projection:
        projection.edit(0, len(source) - len(render_source), "")
        projection.finish(render_source)
    if render_body and not extensions.captions_references:
        body_start = len(render_source) - len(md_body)
        md_body = navigation_links.mark_heading_ids(render_source, extensions, projection=projection)[body_start:]
    if projection:
        projection.edit(0, len(projection.text) - len(md_body), "")
        projection.finish(md_body)
    return yaml_dict, md_body, navigation_links


@dataclass(slots=True)
class _Parsed:
    nodes: list[dict[str, Any]]
    notes: NoteContext
    navigation: DocxNavigationLinks
    fields: dict[str, Any]
    links: LinkRuntimeConfig
    sha256: str
    diagnostics: list[dict[str, Any]]
    missing: bool
    unanchored: int


def _parse_segments(
    context: DocumentStyleConverterContext,
    authored_content: str,
    extensions: MarkdownExtensions,
    numbering: HeadingPolicy,
    numbering_provenance: NumberingProvenance,
    *,
    render_body: bool,
    scheme_config: dict[str, dict[str, str]] | None,
    supported_heading_levels: set[int] | None,
    declared_resource_resolver: DeclaredResourceResolver | BoundMarkdown | None,
    source_input: FileRef | None,
    resource_source_path: str,
    input_bytes: int,
    t_start: float,
) -> _Parsed | ConversionResult:
    """Resolve source-local state, joining only the completed block sequences."""
    workspace = context.workspace
    options = context.request.options
    task_id = context.request.request_id
    cancellable = context.cancellation
    progress = context.progress
    remove_num, add_num, render_mode = numbering.remove, numbering.add, numbering.mode
    numbering_text = render_mode == "text"
    numbering_comments = bool(_config_value(context.config, "template_fill.gongwen_numbering_comments", False))
    direct_number_suite = extensions.captions_references
    cleanup_rules = getattr(context, "heading_cleanup_rules", ()) or ()
    unanchored_number_comments = 0
    bound = declared_resource_resolver if isinstance(declared_resource_resolver, BoundMarkdown) else None
    cleaned_ast = []
    note_ctx = NoteContext()
    missing_embedded_sources = 0

    def record_missing_embed() -> None:
        nonlocal missing_embedded_sources
        missing_embedded_sources += 1

    # Authenticate every segment before inserting private occurrence handles.
    provider = None
    if direct_number_suite:
        provider = (
            _direct_heading_number_provider(scheme_config, supported_levels=supported_heading_levels)
            if scheme_config
            else _no_direct_heading_number
        )
    profile = "number_suite_direct" if direct_number_suite else "frozen_v3"
    try:
        if bound:
            from docwen_plugin_markdown.to_docx.segments import validate_segments

            plans = (
                validate_segments(
                    bound.source,
                    extensions,
                    heading_number_provider=provider,
                    consumer_profile=profile,
                    cancellation_check=cancellable.check,
                )
                if render_body
                else ()
            )
        else:
            plans = (
                prepare_runtime_semantics_v3(
                    authored_content,
                    input_id=str(source_input.metadata.get("machine_input_id", "source") if source_input else "source"),
                    extensions=extensions,
                    consumer_profile=profile,
                    heading_number_provider=provider,
                ),
            )
    except RuntimeSemanticsV3Unsupported as exc:
        return _semantic_v3_failure(task_id, t_start, str(exc), [], input_bytes=input_bytes)
    source_diagnostics = [item for plan in plans for item in plan.analysis.diagnostics]
    if any(plan.analysis.has_errors for plan in plans):
        return _semantic_v3_failure(
            task_id,
            t_start,
            "Markdown v3 source semantics are invalid.",
            [_semantic_v3_diagnostic(item) for item in source_diagnostics],
            input_bytes=input_bytes,
        )
    link_config = _request_link_config(context.config)
    navigation_links = DocxNavigationLinks(link_config, allow_implicit=True) if bound else None
    formatter = HeadingFormatter(scheme_config) if bound and scheme_config and numbering_text else None
    yaml_dict = {}
    combined_ast = []
    progress.report_progress(15.0, "Preprocessing Markdown")
    remove_numbering = remove_num or (add_num and render_mode == "word_native")
    for index in range(len(plans) or 1):
        cancellable.check()
        segment = bound.source.segments[index] if bound else None
        semantic_v3_plan = plans[index] if plans else None
        projection = None
        if semantic_v3_plan and render_body:
            base = segment.range.start if segment else 0
            original = authored_content[base : segment.range.end] if segment else authored_content
            identity = semantic_v3_plan.analysis.projection["source"]
            projection = MarkdownProjection(
                original, identity["input_id"], identity["sha256"], base, check=cancellable.check
            )
            previous = 0
            for start, end, delta in semantic_v3_plan.edits:
                projection.edit(start, end, semantic_v3_plan.shielded_source[start + previous : end + delta])
                previous = delta
            projection.finish(semantic_v3_plan.shielded_source)
        if segment and bound:
            assert navigation_links is not None
            navigation_links.begin_segment(segment.id)
            content = bound.project(
                segment,
                semantic_v3_plan,
                link_config,
                projection=projection,
                cleanup_rules=cleanup_rules if remove_numbering else None,
            )
        else:
            assert semantic_v3_plan is not None
            content = semantic_v3_plan.shielded_source
        if render_body:
            assert semantic_v3_plan is not None
            original = authored_content[segment.range.start : segment.range.end] if segment else authored_content
            for missing in missing_image_references(
                original, extensions, offset=segment.range.start if segment else 0, cancellation_check=cancellable.check
            ):
                source_diagnostics.append(
                    {
                        "severity": "warning",
                        "code": "docwen.markdown.image.reference_missing",
                        "message": "Image reference has no definition in this source. The marker was kept as text.",
                        "evidence_schema": DIAGNOSTIC_EVIDENCE_SCHEMA,
                        "source": semantic_v3_plan.analysis.projection["source"],
                        "range": missing.to_dict(),
                    }
                )
        if render_body and remove_numbering:
            content = remove_md_numbering(
                content,
                rules=cleanup_rules,
                extended_headings=extensions.extended_headings,
                structural_tables=extensions.structural_tables,
                removed_prefix_marker=numbering_provenance.mark_removed,
                projection=projection,
            )
        if render_body and add_num and numbering_text:
            content = add_md_numbering(
                content,
                scheme=formatter or numbering.scheme,
                registry=context.numbering_registry,
                extended_headings=extensions.extended_headings,
                structural_tables=extensions.structural_tables,
                prefix_marker=numbering_provenance.mark,
                projection=projection,
            )
        segment_yaml, md_body, navigation_links = _prepare_source_body(
            content,
            link_config,
            extensions,
            render_body=render_body,
            declared_inputs=declared_resource_resolver is not None,
            navigation_links=navigation_links,
            projection=projection,
            cancellation_check=cancellable.check,
        )
        if not index:
            yaml_dict = segment_yaml
        if not render_body:
            break
        assert semantic_v3_plan is not None
        # Numbering may have changed the full shielded source. Use the
        # freshly extracted body rather than the plan's old YAML offset.
        link_source = md_body
        if isinstance(declared_resource_resolver, DeclaredResourceResolver):
            reject_declared_input_link_lookups(
                link_source,
                wiki_mode=link_config.non_embed_wiki_mode,
                declared_wiki_link=declared_resource_resolver.resolve_wiki_link,
            )
        image_scope = secrets.token_urlsafe(24)
        image_sources: dict[str, tuple[str, str]] = {}
        cancellable.check()
        navigation_links.projection = projection
        md_body = process_markdown_links(
            link_source,
            resource_source_path,
            projection=projection,
            include_front_matter=False,
            link_config=link_config,
            target_format="docx",
            hyperlink_projection=navigation_links.issue,
            local_lookup_allowed=declared_resource_resolver is None,
            temp_dir=str(workspace.staging_dir),
            image_scope=image_scope,
            image_sources=image_sources,
            image_originals=bound.originals if bound else None,
            extended_headings=extensions.extended_headings,
            structural_tables=extensions.structural_tables,
            protect_source_comments=True,
            cancellation_check=cancellable.check,
            on_missing_embed=record_missing_embed,
            declared_image=(
                declared_resource_resolver.resolve_image if declared_resource_resolver is not None else None
            ),
            declared_wiki_link=(
                declared_resource_resolver.resolve_wiki_link if declared_resource_resolver is not None else None
            ),
        )
        cancellable.check()
        navigation_links.projection = None
        origins = (
            {key: bound.origins[original] for key, (original, _) in image_sources.items() if original in bound.origins}
            if bound
            else {}
        )
        if bound:
            image_sources = {
                key: (bound.originals.get(original, original), value)
                for key, (original, value) in image_sources.items()
            }
        md_body = materialize_image_placeholders(
            md_body,
            projection=projection,
            image_scope=image_scope,
            image_sources=image_sources,
            extended_headings=extensions.extended_headings,
            structural_tables=extensions.structural_tables,
        )

        # 2d. Validate the cross-project footnote/endnote contract and
        # create a request-local parser projection.  The source Markdown
        # is never rewritten.
        try:
            cancellable.check()
            md_body = normalize_note_syntax(
                md_body,
                projection=projection,
                typed_endnotes=extensions.typed_endnotes,
                segment_id=segment.id if segment and bound and len(bound.source.segments) > 1 else "",
            )
        except NoteWritebackError as exc:
            return _note_failure(task_id, t_start, exc, numbering_provenance=numbering_provenance)

        # 2e. Detect heading merge boundaries
        heading_merge_mode = merge_mode(options, {} if bound else context.config)
        # 2g. Parse with extended mistune
        if index == 0:
            progress.report_progress(30.0, "Parsing Markdown")
        cancellable.check()
        md_body, numbering_prefixes, segment_comments = numbering_provenance.prepare_source(
            md_body,
            projection=projection,
            extended_headings=extensions.extended_headings,
            structural_tables=extensions.structural_tables,
        )
        if numbering_comments:
            unanchored_number_comments += segment_comments
        raw_ast = parse_markdown_text(
            md_body, auto_link_bare_url=False, extensions=extensions, consume_initial_bom=False, projection=projection
        )
        navigation_links.attach_sources(raw_ast, authored_content)
        restore_authored_image_nodes(raw_ast, image_sources, origins=origins)
        unanchored_number_comments += annotate_numbering_prefixes(
            raw_ast,
            numbering_prefixes,
            comments=numbering_comments and numbering_text,
            text_numbering=add_num and numbering_text,
        )
        if numbering_comments and supported_heading_levels is not None:
            annotate_native_numbering(raw_ast, supported_heading_levels or set())
        cancellable.check()
        try:
            raw_ast = apply_runtime_semantics_v3(raw_ast, semantic_v3_plan)
        except RuntimeSemanticsV3InvariantError as exc:
            return _semantic_v3_internal_failure(
                task_id,
                t_start,
                str(exc),
                input_bytes=input_bytes,
            )
        except RuntimeSemanticsV3Unsupported as exc:
            return _semantic_v3_failure(
                task_id,
                t_start,
                str(exc),
                [],
                input_bytes=input_bytes,
            )
        navigation_links.attach_heading_ids(raw_ast)

        # The paragraph policy applies only to ordinary authored prose.
        # Semantic source owners and nested containers are not split.
        default_line_paragraph = _config_value(context.config, "conversion.md_to_docx.each_line_paragraph", False)
        each_line_paragraph = options.get("each_line_paragraph", default_line_paragraph)
        if each_line_paragraph is True:
            raw_ast = split_plain_paragraph_lines(raw_ast)

        # 2h. Annotate AST with merge info
        cancellable.check()
        annotate_ast_with_merges(
            raw_ast,
            mode=heading_merge_mode,
            punctuation=_request_heading_merge_punctuation(options, context.config),
        )

        if segment:
            navigation_links.end_segment(raw_ast)
        combined_ast.extend(raw_ast)

    assert navigation_links is not None
    if render_body:
        # 2j. Extract notes from AST
        cancellable.check()
        cleaned_ast, note_ctx = extract_notes_from_ast(combined_ast)

    if bound:
        source_sha256 = bound.source.source.sha256
    else:
        assert plans
        source_sha256 = plans[0].source_sha256
    return _Parsed(
        cleaned_ast,
        note_ctx,
        navigation_links,
        yaml_dict,
        link_config,
        source_sha256,
        source_diagnostics,
        bool(missing_embedded_sources),
        unanchored_number_comments,
    )


class MdToDocxConverter:
    """Convert Markdown to DOCX using the 5-stage template-driven pipeline.

    Stage 1 (YAML): Extract front matter via ``extract_yaml_front_matter()``.
    Stage 2 (Parse): Parse cleaned Markdown via ``parse_markdown_text()``.
    Stage 3 (Template): Load template, find placeholders, extract body font.
    Stage 4 (Render & Fill): Render AST to paragraphs, inject into template.
    Stage 5 (Post): Save DOCX, write notes + numbering parts, inject metadata.
    """

    def convert(self, context: DocumentStyleConverterContext) -> ConversionResult:
        t_start = time.monotonic()
        task_id = context.request.request_id
        cancellable = context.cancellation
        logger = context.logger
        progress = context.progress
        workspace = context.workspace
        options = context.request.options

        try:
            # ── 1. Cancellation guard ──────────────────────────────────
            cancellable.check()

            # ── 2. Read input ──────────────────────────────────────────
            input_path = workspace.input_path
            resource_source_path = link_source_path(context.request, input_path)
            declared_inputs = workspace.input_resources()
            if claims_resolved_v4_inputs(declared_inputs):
                # The resolved-document port is an exact-two capability, not
                # a source-file compatibility mode. A partial role claim is
                # routed here as well and fails closed before the historical
                # reader, v3 parser, link resolver, or source-number controls
                # can observe either JSON resource.
                from docwen_plugin_markdown.to_docx.resolved_v4_route import (
                    convert_resolved_v4_to_docx,
                )

                return convert_resolved_v4_to_docx(context, started_at=t_start)
            try:
                bibliography_fragment = load_bibliography_resource(declared_inputs)
            except BibliographyConversionError as exc:
                return _bibliography_failure(task_id, t_start, exc)
            source_input = next((item for item in declared_inputs if item.input_role == "source"), None)
            declared_resource_resolver = None
            bound = None
            if source_input is not None and "markdown_analysis" in source_input.metadata:
                bound = BoundMarkdown(
                    source_input,
                    declared_inputs,
                    source_input.metadata["markdown_bindings"],
                    Path(workspace.staging_dir),
                    cancellable.check,
                )
                declared_resource_resolver = bound
            elif "resource_bindings" in options:
                raise ValueError("Bound Markdown requires a validated source snapshot")
            elif source_input is not None and source_input.logical_path:
                declared_resource_resolver = DeclaredResourceResolver(
                    source_logical_path=source_input.logical_path,
                    resources={
                        item.logical_path: item.path for item in declared_inputs if item.input_role == "linked_resource"
                    },
                    staging_dir=Path(workspace.staging_dir),
                )
            progress.report_progress(5.0, "Reading Markdown input")
            if bound:
                content = bound.source.text
                input_bytes = len(content.encode())
            else:
                content, input_bytes = read_input_markdown(input_path)
            cancellable.check()
            authored_content = content
            extensions = (
                bound.analysis.extensions
                if bound
                else resolve_markdown_extensions(options, context.config, direction="input")
            )
            if isinstance(declared_resource_resolver, DeclaredResourceResolver):
                declared_resource_resolver = declared_resource_resolver.with_bindings(
                    content,
                    options.get("markdown_resource_bindings"),
                    structural_tables=extensions.structural_tables,
                    extended_headings=extensions.extended_headings,
                )

            try:
                doc = (
                    load_snapshot(bound.template_bytes, cancellable.check)
                    if bound
                    else resolve_template(options.get("template_name"))
                )
                render_body = template_has_body(doc)
            except TemplatePackageError as exc:
                return ConversionResult(
                    task_id=task_id,
                    success=False,
                    error=ConversionErrorInfo(
                        error_type="invalid_input",
                        message=str(exc),
                        diagnostic_code=exc.diagnostic_code,
                    ),
                    diagnostics=[
                        ConversionDiagnostic(
                            level="error",
                            message=str(exc),
                            code=exc.diagnostic_code,
                        )
                    ],
                    metrics=ConversionMetrics(
                        duration_ms=(time.monotonic() - t_start) * 1000.0,
                        input_bytes=input_bytes,
                    ),
                )

            # ── 3. Resolve one request-owned Heading numbering policy ──
            numbering = heading_policy(options, context.config)
            add_num, render_mode = numbering.add, numbering.mode
            word_native_translation = None
            approximate_warning: str | None = None
            scheme = ""
            scheme_config: dict[str, dict[str, str]] | None = None
            supported_heading_levels: set[int] | None = None

            direct_number_suite = bool(extensions.captions_references)
            if add_num and render_body:
                scheme = numbering.scheme
                try:
                    scheme_config = resolve_heading_numbering_scheme(
                        scheme,
                        context.numbering_registry,
                    )
                    if render_mode == "word_native":
                        from docwen_core.text.numbering_word_adapter import (
                            translate_scheme,
                        )

                        translation = translate_scheme(scheme_config)
                        if translation.verdict == "unsupported":
                            return ConversionResult(
                                task_id=task_id,
                                success=False,
                                error=ConversionErrorInfo(
                                    error_type="unsupported_numbering",
                                    message=(
                                        f"Scheme '{scheme}' is not compatible "
                                        f"with word_native output: {translation.reason}"
                                    ),
                                    diagnostic_code="MD2DOCX-NUMBERING-UNSUPPORTED",
                                ),
                                diagnostics=[
                                    ConversionDiagnostic(
                                        level="error",
                                        message=(
                                            f"Scheme '{scheme}' cannot be translated to Word native "
                                            f"numbering: {translation.reason}"
                                        ),
                                        code="MD2DOCX-NUMBERING-UNSUPPORTED",
                                    )
                                ],
                                metrics=ConversionMetrics(
                                    duration_ms=(time.monotonic() - t_start) * 1000.0,
                                ),
                            )
                        word_native_translation = translation
                        supported_heading_levels = {level.ilvl + 1 for level in translation.levels}
                        if translation.verdict == "approximate":
                            approximate_warning = (
                                f"Scheme '{scheme}' uses numbering styles "
                                f"that Word cannot render natively for "
                                f"levels 6-9. Those headings will appear "
                                f"without numbering. Details: {translation.reason}"
                            )
                except NumberingSchemeResolutionError as exc:
                    return _numbering_resolution_failure(task_id, t_start, exc)

            numbering_provenance = NumberingProvenance(authored_content)
            parsed = _parse_segments(
                context,
                authored_content,
                extensions,
                numbering,
                numbering_provenance,
                render_body=render_body,
                scheme_config=scheme_config,
                supported_heading_levels=supported_heading_levels,
                declared_resource_resolver=declared_resource_resolver,
                source_input=source_input,
                resource_source_path=resource_source_path,
                input_bytes=input_bytes,
                t_start=t_start,
            )
            if isinstance(parsed, ConversionResult):
                return parsed
            cleaned_ast = parsed.nodes
            note_ctx = parsed.notes
            navigation_links = parsed.navigation
            yaml_dict = parsed.fields
            link_config = parsed.links

            # Both Markdown ports share table ownership; v3 has already authenticated all other syntax.
            cancellable.check()
            render_nodes, table_diagnostics = annotate_table_semantics(cleaned_ast)
            cleaned_ast.clear()
            cancellable.check()
            if any(item.level == "error" for item in table_diagnostics):
                return ConversionResult(
                    task_id=task_id,
                    success=False,
                    error=ConversionErrorInfo(
                        error_type="invalid_document_semantics",
                        message="Markdown document semantics are invalid.",
                        diagnostic_code="MD2DOCX-DOCUMENT-SEMANTICS-INVALID",
                    ),
                    diagnostics=[
                        ConversionDiagnostic(
                            level=item.level,
                            message=item.message,
                            code=item.code,
                        )
                        for item in table_diagnostics
                    ],
                    metrics=ConversionMetrics(
                        duration_ms=(time.monotonic() - t_start) * 1000.0,
                        input_bytes=input_bytes,
                    ),
                )

            # ── Stage 3: Template resolution ──────────────────────────
            progress.report_progress(40.0, "Resolving template")
            code_font = _option_or_config(
                options,
                "code_font",
                context.config,
                "conversion.code_detection.code_font",
                "Consolas",
            )
            code_background_color = _option_or_config(
                options,
                "code_background_color",
                context.config,
                "conversion.code_detection.code_background_color",
                "E7E6E6",
            )

            try:
                validate_bibliography_placement(doc, bibliography_fragment)
            except BibliographyConversionError as exc:
                return _bibliography_failure(task_id, t_start, exc)
            try:
                doc, managed_styles = complete_managed_styles(
                    doc,
                    context.document_style_catalog,
                    code_font=code_font,
                    code_background_color=code_background_color,
                )
            except ManagedStyleCompletionError as exc:
                return ConversionResult(
                    task_id=task_id,
                    success=False,
                    error=ConversionErrorInfo(
                        error_type=exc.error_type,
                        message=str(exc),
                        diagnostic_code=exc.diagnostic_code,
                    ),
                    diagnostics=[
                        ConversionDiagnostic(
                            level="error",
                            message=str(exc),
                            code=exc.diagnostic_code,
                        )
                    ],
                    metrics=ConversionMetrics(
                        duration_ms=(time.monotonic() - t_start) * 1000.0,
                        input_bytes=input_bytes,
                    ),
                )
            placeholder_para = find_body_placeholder(doc)
            render_body = placeholder_para is not None
            try:
                if render_body:
                    prepare_note_context_for_document(doc, note_ctx)
            except NoteWritebackError as exc:
                return _note_failure(task_id, t_start, exc)
            placeholder_map = template_fields(doc)
            try:
                bibliography_anchor = prepare_bibliography_anchor(
                    doc,
                    bibliography_fragment,
                    bibliography_style_id=managed_styles.style_id("bibliography"),
                )
            except BibliographyConversionError as exc:
                return _bibliography_failure(task_id, t_start, exc)
            # Generated fields and metadata must never inherit a binding handle
            # from a selected alias. Use the same original values as analysis.
            authored = bound.authored_fields if bound else yaml_dict
            template_yaml = fill_title(authored, placeholder_map, context.request.source_stem)
            if bound:
                navigation_links.begin_segment(bound.source.segments[0].id)
            yaml_links = YamlLinkProjection(
                resource_source_path,
                link_config,
                declared_inputs=declared_resource_resolver is not None,
                navigation_links=navigation_links,
                bound_links=bound.field_links if bound else None,
            )
            for key in placeholder_map:
                if key not in template_yaml:
                    continue
                if bound:
                    if key in BODY_PLACEHOLDER_ALIASES or key not in authored or authored[key] != template_yaml[key]:
                        continue
                    template_yaml[key] = yaml_links.project(yaml_dict[key])
                else:
                    template_yaml[key] = yaml_links.project(template_yaml[key])
            if bound:
                bound.verify()
            body_font = extract_body_font(doc)
            body_style = extract_body_style(doc)
            body_paragraph_format = extract_body_paragraph_format(doc)
            body_run_format = extract_body_run_format(doc)

            # Resolve formatting options
            heading_formatting_mode = _option_or_config(
                options,
                "heading_formatting_mode",
                context.config,
                "conversion.md_to_docx.heading_formatting_mode",
                "remove",
                allowed={"apply", "keep", "remove"},
            )
            table_header_formatting_mode = _option_or_config(
                options,
                "table_header_formatting_mode",
                context.config,
                "conversion.md_to_docx.table_header_formatting_mode",
                "remove",
                allowed={"apply", "keep", "remove"},
            )
            formatting_mode = _resolve_body_formatting_mode(options, context.config)
            mermaid_mode = _option_or_config(
                options,
                "mermaid_mode",
                context.config,
                "conversion.md_to_docx.mermaid_mode",
                "code",
                allowed={"code", "image"},
            )
            table_style_mode = _option_or_config(
                options,
                "table_style_mode",
                context.config,
                "document.style.table.md_to_docx.table_style_mode",
                "builtin",
                allowed={"builtin", "custom"},
            )
            builtin_style_key = _option_or_config(
                options,
                "builtin_style_key",
                context.config,
                "document.style.table.md_to_docx.builtin_style_key",
                "three_line_table",
            )
            custom_style_name = _option_or_config(
                options,
                "custom_style_name",
                context.config,
                "document.style.table.md_to_docx.custom_style_name",
                "",
            )
            table_style_name = _resolve_table_style_name(table_style_mode, builtin_style_key, custom_style_name)
            table_style_key = _normalize_table_style_key(builtin_style_key) if table_style_mode == "builtin" else None
            quote_style_levels = _resolve_quote_style_levels(context.config)
            template_style_keys = _resolve_template_style_keys(context.config)

            # HR mapping: dash/asterisk/underscore → text separator
            hr_mapping = options.get("hr_mapping")
            hr_actions = _resolve_horizontal_rule_actions(context.config)

            # ── Stage 4: Render & Fill ────────────────────────────────
            cancellable.check()
            progress.report_progress(55.0, "Rendering AST to paragraphs")

            semantic_v3_session = None
            renderer = None
            paragraphs = []
            if render_body:
                semantic_v3_session = DocxSemanticsV3Session(
                    doc,
                    source_sha256=parsed.sha256,
                    standalone_caption_authority=direct_number_suite,
                    caption_style_bindings=tuple(
                        CaptionStyleBindingV3(
                            semantic_key=semantic_key,
                            resolved_style_id=managed_styles.style_id(semantic_key),
                            visible_name=managed_styles.get(semantic_key).name or "",
                        )
                        for semantic_key in (
                            "figure_caption",
                            "table_caption",
                            "equation_caption",
                            "code_block_caption",
                        )
                    ),
                )

                # Create renderer with explicit doc object (does NOT create its own Document)
                renderer = MdToDocxRenderer(
                    doc=doc,
                    section_context=SectionBreakContext(doc, placeholder_para),
                    body_font=body_font,
                    body_style=body_style,
                    body_paragraph_format=body_paragraph_format,
                    body_run_format=body_run_format,
                    code_font=code_font,
                    code_bg_color=code_background_color,
                    heading_formatting_mode=heading_formatting_mode,
                    table_header_formatting_mode=table_header_formatting_mode,
                    formatting_mode=formatting_mode,
                    table_style_name=table_style_name,
                    table_style_key=table_style_key,
                    quote_style_levels=quote_style_levels,
                    template_style_keys=template_style_keys,
                    managed_styles=managed_styles,
                    semantic_v3_session=semantic_v3_session,
                    navigation_links=navigation_links,
                    hr_mapping=hr_mapping,
                    hr_actions=hr_actions,
                    cancellation=cancellable,
                    note_ctx=note_ctx,
                    loss_comments=bool(_config_value(context.config, "conversion.loss_comments", True)),
                    defer_loss_comments=True,
                    loss_messages=getattr(context, "loss_messages", {}),
                    source_file_path=resource_source_path or None,
                    declared_resource_resolver=declared_resource_resolver,
                    mermaid_mode=mermaid_mode,
                    mermaid_cli_path=str(context.config.get("conversion.md_to_docx.mermaid_cli_path", "") or ""),
                    mermaid_work_dir=str(workspace.staging_dir),
                    content_extent=body_content_extent(doc, placeholder_para),
                )
                try:
                    from docwen_plugin_markdown.to_docx.content import freeze_markdown

                    content_tree = freeze_markdown(
                        render_nodes, anchor_hints=navigation_links.hints, check=cancellable.check
                    )
                    del render_nodes
                    paragraphs = renderer.render_content(content_tree)
                except DocxSemanticsV3Error as exc:
                    return _semantic_v3_failure(
                        task_id,
                        t_start,
                        str(exc),
                        [],
                        input_bytes=input_bytes,
                    )

            # Inject paragraphs into template + fill YAML placeholders
            progress.report_progress(70.0, "Filling template")
            fill_template(
                doc=doc,
                yaml_dict=template_yaml,
                rendered_paragraphs=paragraphs,
                placeholder_para=placeholder_para,
                placeholder_map=placeholder_map,
                gongwen_fields_enabled=template_gongwen_fields_enabled(context.config),
                attachment_alignment=template_attachment_alignment(context.config),
                list_separator=template_list_separator(context.config),
            )
            yaml_links.materialize(doc)
            metadata_yaml = yaml_links.plain(template_yaml)
            if semantic_v3_session is not None:
                try:
                    semantic_v3_session.finalize_document()
                except DocxSemanticsV3Error as exc:
                    return _semantic_v3_failure(
                        task_id,
                        t_start,
                        str(exc),
                        [],
                        input_bytes=input_bytes,
                    )
            if bibliography_anchor is not None:
                try:
                    DocxSemanticRenderer(doc).render_bibliography_fragment(
                        bibliography_fragment or SemanticBibliographyFragment(entries=()),
                        placeholder_anchor=bibliography_anchor,
                        fallback_style_id=managed_styles.style_id("bibliography"),
                        hyperlink_style_id=managed_styles.style_id("hyperlink"),
                    )
                except SemanticDocumentValidationError as exc:
                    message = exc.diagnostics[0].message if exc.diagnostics else str(exc)
                    return _bibliography_failure(
                        task_id,
                        t_start,
                        BibliographyConversionError(
                            "MD2DOCX-BIBLIOGRAPHY-OOXML-CONFLICT",
                            message,
                        ),
                    )

            # ── Stage 5: Post (save + notes + numbering) ──────────────
            cancellable.check()
            progress.report_progress(80.0, "Writing DOCX to staging")

            output_path = workspace.create_artifact_path(ARTIFACT_KIND_PRIMARY, ".docx")
            suggested_name = f"{context.request.source_stem}.docx"

            # Inject DOCX metadata (title/subject) from YAML
            if metadata_yaml:
                _inject_docx_metadata(doc, metadata_yaml)

            from docwen_core.docx_table_roles import inject_table_roles, prepare_table_roles

            table_roles = prepare_table_roles(doc)
            heading_targets = _save_rendered_document(
                doc, output_path, renderer, native_headings=word_native_translation is not None
            )

            # Write footnote/endnote body elements into the DOCX ZIP parts
            deferred_note_references = 0
            if render_body and note_ctx.has_notes:
                try:
                    deferred_note_references = write_notes_to_docx(output_path, note_ctx)
                except NoteWritebackError as exc:
                    return _note_failure(task_id, t_start, exc, output_path=output_path)

            # Write Word-native list numbering definitions
            if renderer is not None and renderer.list_numbering.has_definitions:
                from docwen_plugin_markdown.to_docx.numbering import (
                    write_numbering_to_docx,
                )

                write_numbering_to_docx(output_path, renderer.list_numbering)

            # Write Word-native heading numbering definitions
            if heading_targets is not None and word_native_translation is not None:
                from docwen_plugin_markdown.to_docx.heading_numbering import (
                    write_heading_numbering_to_docx,
                )

                write_heading_numbering_to_docx(
                    output_path,
                    word_native_translation,
                    targets=heading_targets,
                )

            if semantic_v3_session is not None:
                try:
                    semantic_v3_session.write_package(output_path)
                except DocxSemanticsV3Error as exc:
                    return _semantic_v3_failure(
                        task_id,
                        t_start,
                        str(exc),
                        [_semantic_v3_package_diagnostic(str(exc))],
                        input_bytes=input_bytes,
                        output_path=output_path,
                    )

            inject_table_roles(Path(output_path), table_roles)
            try:
                validate_managed_style_package(
                    Path(output_path).read_bytes(),
                    context.document_style_catalog,
                    managed_styles,
                )
            except ManagedStyleCompletionError as exc:
                Path(output_path).unlink(missing_ok=True)
                return ConversionResult(
                    task_id=task_id,
                    success=False,
                    error=ConversionErrorInfo(
                        error_type=exc.error_type,
                        message=str(exc),
                        diagnostic_code=exc.diagnostic_code,
                    ),
                    diagnostics=[ConversionDiagnostic(level="error", message=str(exc), code=exc.diagnostic_code)],
                    metrics=ConversionMetrics(
                        duration_ms=(time.monotonic() - t_start) * 1000.0,
                        input_bytes=input_bytes,
                    ),
                )

            if semantic_v3_session is not None:
                try:
                    semantic_v3_session.prove_package(output_path)
                except DocxSemanticsV3Error as exc:
                    return _semantic_v3_failure(
                        task_id,
                        t_start,
                        str(exc),
                        [_semantic_v3_package_diagnostic(str(exc))],
                        input_bytes=input_bytes,
                        output_path=output_path,
                    )

            output_bytes = Path(output_path).stat().st_size

            # ── 6. Register artifact ───────────────────────────────────
            artifact = ArtifactManifest(
                artifact_id=f"{task_id}-docx",
                kind=ARTIFACT_KIND_PRIMARY,
                staging_path=output_path,
                suggested_name=suggested_name,
                media_type=MEDIA_TYPE_DOCX,
                is_primary=True,
                metadata={
                    "source_format": "markdown",
                    "target_format": "docx",
                },
            )

            # ── 7. Return success ──────────────────────────────────────
            elapsed_ms = (time.monotonic() - t_start) * 1000.0
            diagnostics = _success_diagnostics(
                semantic_v3_diagnostics=parsed.diagnostics,
                semantic_diagnostics=table_diagnostics,
                style_conflicts=managed_styles.conflicts,
                renderer=renderer,
                messages=getattr(context, "loss_messages", {}),
                include_source_content=not has_synthetic_source(context.request),
                missing_embedded_sources=parsed.missing,
                unanchored_number_comments=parsed.unanchored,
                approximate_warning=approximate_warning,
                deferred_note_references=deferred_note_references,
            )

            located: list[ConversionDiagnostic] = []
            if bound:
                for reason, span in bound.omitted:
                    navigation = reason == "navigation"
                    located.append(
                        ConversionDiagnostic(
                            level="warning",
                            code="docwen.markdown.navigation.unresolved"
                            if navigation
                            else "docwen.markdown.embed.literal",
                            message="Internal link could not be resolved and was rendered as text."
                            if navigation
                            else "The note embed was preserved as literal text.",
                            evidence_schema=DIAGNOSTIC_EVIDENCE_SCHEMA,
                            source=bound.source.source,
                            range=span,
                        )
                    )
            if bound and bound.animated_inputs:
                for selections in bound.selections.values():
                    for request, binding in selections:
                        if binding.input_id in bound.animated_inputs:
                            diagnostics.append(
                                ConversionDiagnostic(
                                    level="warning",
                                    code="docwen.markdown.image.animation_first_frame",
                                    message="Animated WebP was exported as its first frame in Word.",
                                    evidence_schema=DIAGNOSTIC_EVIDENCE_SCHEMA,
                                    source=bound.source.source,
                                    range=request.range,
                                )
                            )
            for origin in navigation_links.unresolved.values():
                if origin is None:
                    continue
                located.append(
                    ConversionDiagnostic(
                        level="warning",
                        code="docwen.markdown.navigation.unresolved",
                        message="Internal link could not be resolved and was rendered as text.",
                        evidence_schema=DIAGNOSTIC_EVIDENCE_SCHEMA,
                        source=DiagnosticSource(origin.input_id, origin.sha256),
                        range=DiagnosticRange(origin.start, origin.end),
                        related_ranges=(DiagnosticRange(origin.definition_start, origin.definition_end),)
                        if origin.definition_start is not None and origin.definition_end is not None
                        else (),
                    )
                )
            diagnostics.extend(sorted(located, key=lambda item: item.range.start if item.range else 0))
            if None in navigation_links.unresolved.values():
                diagnostics.append(
                    ConversionDiagnostic(
                        level="warning",
                        code="MD2DOCX-NAVIGATION-UNRESOLVED",
                        message="Some internal links could not be resolved and were rendered as text.",
                    )
                )
            result = ConversionResult(
                task_id=task_id,
                success=True,
                artifacts=[artifact],
                metrics=ConversionMetrics(
                    duration_ms=elapsed_ms,
                    input_bytes=input_bytes,
                    output_bytes=output_bytes,
                ),
                diagnostics=diagnostics,
            )
            # All fallible result/diagnostic construction is complete before
            # the workspace gains ownership. Registration is the final state
            # mutation, so a later generic error cannot leak a failed artifact.
            progress.report_progress(100.0, "Done")
            logger.info(f"MD→DOCX complete: {input_path} → {suggested_name}")
            workspace.add_artifact(artifact)
            return result

        except (CancellationRequested, ExternalProcessCleanupUnconfirmed):
            pending_output = locals().get("output_path")
            if isinstance(pending_output, str):
                Path(pending_output).unlink(missing_ok=True)
            raise
        except Exception as exc:
            pending_output = locals().get("output_path")
            if isinstance(pending_output, str):
                Path(pending_output).unlink(missing_ok=True)
            elapsed_ms = (time.monotonic() - t_start) * 1000.0
            error_text = conversion_error_text(context.request, exc)
            provenance = locals().get("numbering_provenance")
            if isinstance(provenance, NumberingProvenance):
                error_text = provenance.strip_markers(error_text)
            diagnostic_code = exc.diagnostic_code if isinstance(exc, GongwenFieldPlacementError) else "MD2DOCX-ERROR"
            logger.error(f"MD→DOCX failed: {error_text}")
            return ConversionResult(
                task_id=task_id,
                success=False,
                error=ConversionErrorInfo(
                    error_type="conversion_failed",
                    message=error_text,
                    diagnostic_code=diagnostic_code,
                ),
                metrics=ConversionMetrics(duration_ms=elapsed_ms),
                diagnostics=[
                    ConversionDiagnostic(
                        level="error",
                        message=f"MD→DOCX conversion failed: {error_text}",
                        code=diagnostic_code,
                    )
                ],
            )
