"""Real DOCX → Markdown converter using python-docx.

This module implements the core conversion logic for ROUTE-DOC-001
(document → md).  It reads a .docx file, extracts its content
(paragraphs, headings, tables, images), and produces a Markdown
document in the staging directory.

The converter:
- Only writes to staging via ``WorkspaceHandle``.
- Checks cancellation before expensive operations.
- Reports progress through ``ProgressSink``.
- Returns a ``ConversionResult`` with ``ArtifactManifest`` entries.
"""

from __future__ import annotations

import os
import re
import time
import uuid
from collections.abc import Callable, Mapping
from dataclasses import dataclass, field, replace
from pathlib import Path
from threading import RLock
from typing import TYPE_CHECKING, Any

from docx.oxml.ns import qn

from docwen_core.conversion_loss import ConversionLoss, LossCollector, loss_text
from docwen_core.errors import CancellationRequested
from docwen_core.models.semantic_document import (
    SemanticBlock,
    SemanticDocxSource,
    SemanticImage,
    SemanticList,
    SemanticOCR,
    SemanticQuote,
    SemanticRaw,
    SemanticTable,
    SemanticTableCell,
)
from docwen_core.text.ocr import report_ocr_outcome
from docwen_core.text.ocr_markdown import escape_ocr_text
from docwen_plugin_document.shared.block_content import block_children
from docwen_plugin_document.shared.heading_navigation import HeadingNavigationIndex
from docwen_plugin_document.to_markdown.content_tree import (
    DocxContent,
    DocxFlow,
    cell_leaves,
    images,
    leaves,
    picture_click,
    resolve_table_metadata,
    visible_pictures,
)
from docwen_plugin_document.to_markdown.image_ocr import ImageOcrState, primary_blocks, semantic_ocr, table_grid
from docwen_plugin_document.to_markdown.metadata import build_yaml_header, extract_title_metadata

if TYPE_CHECKING:
    from docwen_core.docx_parsing.list_processing import ListCounterManager
    from docwen_core.docx_parsing.numbering_index import NumberingIndex
    from docwen_core.protocols.execution_context import PluginExecutionContext

from docwen_core.docx_bookmarks import DocxBookmarkInventory, build_docx_bookmark_inventory
from docwen_core.docx_parsing.document_semantics import (
    extract_object_target,
    extract_semantic_caption,
    render_semantic_reference_text,
)
from docwen_core.docx_parsing.format_features import (
    DocxMarkdownFormattingConfig,
    DocxMarkdownSyntaxConfig,
)
from docwen_core.docx_parsing.image_extraction import ImageExtractionNames, ImageInfo, has_image_relationship
from docwen_core.docx_resolved_numbering_recovery import (
    ResolvedNumberingV4Recovery,
    ordinary_container_list_bindings,
)
from docwen_core.docx_semantics_v3 import DocxSemanticsV3Recovery, resource_less_image_marker
from docwen_core.export_semantics import MarkdownExportSemantics
from docwen_core.formula.constants import OMML_NS
from docwen_core.links import RESOURCELESS_IMAGE_CARRIER
from docwen_core.markdown_extensions import MarkdownExtensions, resolve_markdown_extensions
from docwen_core.text.heading_numbering import (
    HeadingFormatter,
    NumberingSchemeResolutionError,
    has_incomplete_numbering_marker,
    marked_heading_prefix,
    resolve_heading_numbering_scheme,
)
from docwen_core.text.image_markdown import build_image_ocr_sidecar
from docwen_plugin_document.to_markdown.formula_extractor import (
    extract_formula_from_element,
)
from docwen_plugin_document.to_markdown.request_policy import (
    DocxMarkdownRequestPolicy,
    build_docx_markdown_request_policy,
)

_LIST_CONTEXT_STYLE_NAMES = {"List Paragraph", "列表段落", "ListParagraph", "List Block", "列表块", "ListBlock"}
_MIN_EXTRA_LIST_INDENT_TWIPS = 300
_COMMONMARK_LIST_PREFIX_RE = re.compile(r"^(?:[*+-]|[0-9]{1,9}[.)]) {1,4}$")
_AUTHENTICATED_FENCED_CLOSER_RE = re.compile(r"^(?P<prefix>[ \t>+*0-9.)\[\]xX-]*?)(?:`{3,}|~{3,})[ \t]*$")


def _report_ocr_best_effort(progress: Any, status: object, *, location: str) -> None:
    report_ocr_outcome(progress, status, location=location)


def _image_is_inside_hyperlink(info: ImageInfo) -> bool:
    source = info.source_element
    return source is not None and (
        picture_click(source) is not None or next(source.iterancestors(qn("w:hyperlink")), None) is not None
    )


class MarkdownFragment(str):
    """Keep block boundaries typed until final assembly."""

    quote: tuple[str, int] | None
    list_item: bool

    def __new__(cls, text: str, *, quote: tuple[str, int] | None = None, list_item: bool = False):
        fragment = super().__new__(cls, text)
        fragment.quote = quote
        fragment.list_item = list_item
        return fragment


def _container_line(prefix: str, text: str = "") -> MarkdownFragment:
    """Use a generated container path for both structural blanks and their content."""
    depth = prefix.count(">")
    quote = (prefix.partition(">")[0], depth) if depth else None
    return MarkdownFragment(prefix + text if text else prefix.rstrip(), quote=quote)


@dataclass
class ParagraphLayout:
    after: list[str] = field(default_factory=list)
    quote_level: int = 0
    list_owner: SemanticList | None = None
    continuation: str = ""
    marker_width: int = 0
    image_anchor: str | None = None
    quote: tuple[str, int] | None = None

    def body(self, prose: str) -> str:
        """An omitted drawing can leave the item with only its child recognition."""
        if prose or not self.after:
            return ""
        blocks, self.after = self.after, []
        return "\n\n".join(blocks)

    def marker(self, marker: str, indent: str = "") -> None:
        self.marker_width = len(marker.expandtabs(4)) if _COMMONMARK_LIST_PREFIX_RE.fullmatch(marker) else 0
        self.continuation = indent + " " * self.marker_width


def _rendered_list_owner_ids(
    groups: tuple[Any, ...], para: Any, para_by_element: dict[int, Any], numbering_index: Any
) -> tuple[str, ...]:
    list_groups = [group for group in groups if group.anchor.block_kind in {"list", "list_item"}]
    if not list_groups:
        return ()
    owner = list_groups[0].anchor
    if owner.block_kind == "list_item" and len(list_groups) > 1 and list_groups[1].anchor.block_kind == "list":
        from docwen_core.docx_parsing.list_processing import detect_list_item

        parent = list_groups[1]
        first_item = para_by_element.get(id(parent.elements[0]))
        # An item and its whole list may each have an ID for the same native list level.
        if first_item is not None and detect_list_item(first_item, numbering_index) == detect_list_item(
            para, numbering_index
        ):
            return (owner.source_id, parent.anchor.source_id)
    return (owner.source_id,)


def _append_ocr_blocks(lines: list[str], blocks: list[str], *, prefix: str = "") -> None:
    if not blocks:
        return
    blank = prefix.rstrip()
    for block in blocks:
        if blank:
            # An explicit blank line in the quote keeps it open after a list marker.
            while lines and not lines[-1].strip():
                lines.pop()
            lines.append(_container_line(prefix))
        elif lines and lines[-1]:
            lines.append("")
        rendered = "\n".join(prefix + line if line else blank for line in block.splitlines()) if prefix else block
        lines.extend((MarkdownFragment(rendered, quote=_container_line(prefix).quote), ""))


def _authenticated_fenced_closing_prefix(authored: str) -> str:
    """Recover a present closer's exact container prefix from proven bytes."""

    physical_lines = authored.splitlines()
    if not physical_lines:
        raise ValueError("nested fenced anchor has no authenticated closing line")
    match = _AUTHENTICATED_FENCED_CLOSER_RE.fullmatch(physical_lines[-1])
    if match is None:
        raise ValueError("nested fenced anchor requires an authenticated present closer")
    return match.group("prefix")


def _nested_ordinary_anchor_marker_prefix(
    outer_groups: tuple[Any, ...], *, rendered_list: tuple[tuple[str, ...], int] | None = None
) -> str:
    """Return the canonical Markdown path for one nested post-block marker."""

    prefix = ""
    rendered_marker_used = False
    for group in reversed(outer_groups):
        kind = group.anchor.block_kind
        if kind in {"block_quote", "callout"}:
            prefix += "> "
        elif kind in {"list", "list_item"}:
            width = 2
            if rendered_list and group.anchor.source_id in rendered_list[0]:
                if rendered_marker_used:
                    continue
                width = rendered_list[1]
                rendered_marker_used = True
            prefix += " " * width
        else:
            raise ValueError("nested ordinary anchor has an unsupported source container")
    return prefix


def _ordered_list_prefix(numbering: NumberingIndex, counter: ListCounterManager, num_id: str, level: int) -> str:
    """Advance one concrete Word item, regardless of its enclosing block."""
    from docwen_core.docx_parsing.list_processing import format_list_marker

    definition = numbering.lookup(num_id, level)
    ordinal = counter.next(num_id, level, start=definition.start if definition else 1)
    if definition is None:
        return format_list_marker("ordered", ordinal) + " "
    return numbering.render_numbering_text(definition, ordinal, parent_counters=counter.snapshot(num_id))


class DocxToMarkdownConverter:
    """Convert a DOCX file to Markdown.

    Uses ``python-docx`` to parse the document structure and produces
    CommonMark-compatible output.  Images embedded in the DOCX are
    extracted to the staging directory.
    """

    # Configurable separators (L1+L2)
    _page_break_separator: str = "---"
    _section_break_separator: str = "***"
    _horizontal_rule_separator: str = "___"
    _preserve_formatting: bool = True
    _preserve_heading_formatting: bool = False
    _preserve_table_header_formatting: bool = False
    _unordered_list_marker_type: str = "dash"
    _list_indent_spaces: int = 4

    def __init__(self) -> None:
        """Create an isolated converter instance for one request."""
        self._source_stem = ""
        self._request_policy = DocxMarkdownRequestPolicy(
            formatting=DocxMarkdownFormattingConfig(),
            syntax=DocxMarkdownSyntaxConfig(),
            style_detector=None,
            export=MarkdownExportSemantics(),
            ocr_blockquote_title="",
        )
        self._request_policy_resolved = False
        self._syntax_config = self._request_policy.syntax
        self._note_extractor: Any | None = None
        self._semantic_bookmark_inventory: DocxBookmarkInventory | None = None
        self._heading_navigation: HeadingNavigationIndex | None = None
        self._semantic_v3_recovery = DocxSemanticsV3Recovery()
        self._extensions = MarkdownExtensions.obsidian()
        self._resolved_v4_recovery: ResolvedNumberingV4Recovery | None = None
        self._ordinary_container_list_bindings: frozenset[tuple[str, str]] = frozenset()
        self._resolved_v4_diagnostics: list[tuple[str, str, str]] = []
        self._projection_diagnostics: list[tuple[str, str, str]] = []
        self._table_role_diagnostics: list[str] = []
        self._formula_diagnostics: list[ConversionLoss] = []
        self._loss_messages: dict[str, str] = {}
        self._table_role_overrides: dict[Any, tuple[int, int]] = {}
        self._image_ocr = ImageOcrState()
        self._pending_artifacts: list[Any] = []
        self._pending_primary_path: str | None = None
        self._conversion_lock = RLock()
        self._image_names: ImageExtractionNames | None = None
        self._inline_image_refs: dict[Any, str] = {}

    def _syntax_for_rendering(self) -> DocxMarkdownSyntaxConfig:
        """Return the request syntax, or the deterministic constructor default."""
        return self._syntax_config

    def _apply_request_policy(self, policy: DocxMarkdownRequestPolicy) -> None:
        """Install one resolved policy before document parsing begins."""
        self._request_policy = policy
        self._request_policy_resolved = True
        self._syntax_config = policy.syntax
        self._page_break_separator = policy.export.page_break_separator
        self._section_break_separator = policy.export.section_break_separator
        self._horizontal_rule_separator = policy.export.horizontal_rule_separator
        self._preserve_formatting = policy.formatting.preserve_formatting
        self._preserve_heading_formatting = policy.formatting.preserve_heading_formatting
        self._preserve_table_header_formatting = policy.formatting.preserve_table_header_formatting
        self._unordered_list_marker_type = policy.syntax.unordered_list
        self._list_indent_spaces = policy.syntax.indent_spaces

    # ── Public entry point ──────────────────────────────────────────

    def convert(self, context: PluginExecutionContext) -> Any:
        """Serialize use of request-owned state on one converter instance."""
        with self._conversion_lock:
            self._discard_pending_artifacts()
            self._image_names = ImageExtractionNames(str(context.workspace.staging_dir))
            self._inline_image_refs = {}
            try:
                return self._convert_once(context)
            finally:
                self._heading_navigation = None
                self._image_ocr = ImageOcrState()
                self._inline_image_refs.clear()

    def _convert_once(self, context: PluginExecutionContext) -> Any:
        """Run the DOCX → Markdown conversion.

        Args:
            context: The plugin execution context providing workspace,
                     config, progress, cancellation, and logger.

        Returns:
            ``ConversionResult`` with staging artifacts.
        """
        self._resolved_v4_diagnostics.clear()
        self._projection_diagnostics.clear()
        self._table_role_diagnostics.clear()
        self._formula_diagnostics.clear()
        self._loss_messages = getattr(context, "loss_messages", {})
        self._table_role_overrides.clear()
        from docwen_core.models.result import (
            ConversionDiagnostic,
            ConversionErrorInfo,
            ConversionMetrics,
            ConversionResult,
        )

        t_start = time.monotonic()
        task_id = context.request.request_id
        input_path = context.workspace.input_path
        self._source_stem = context.request.source_stem
        # 1. Check cancellation before starting
        context.cancellation.check()

        # 2. Report start
        context.progress.report_progress(0.0, "Starting DOCX → Markdown conversion")
        context.logger.info(f"DOCX→MD: reading {input_path}")

        # 3. Read options
        options = context.request.options
        self._extensions = resolve_markdown_extensions(options, context.config, direction="output")

        # Resolve the authoritative request snapshot once before parsing.
        policy = build_docx_markdown_request_policy(context, options)
        self._apply_request_policy(policy)

        document_config = context.config.get("document", {})
        if not isinstance(document_config, Mapping):
            document_config = {}
        remove_numbering = options.get("remove_numbering", document_config.get("to_md_remove_numbering", True))
        add_numbering = options.get("add_numbering", document_config.get("to_md_add_numbering", False))

        heading_formatter = None
        if add_numbering:
            numbering_scheme = options.get(
                "numbering_scheme", document_config.get("to_md_default_scheme", "hierarchical_standard")
            )
            try:
                scheme_config = resolve_heading_numbering_scheme(
                    numbering_scheme,
                    context.numbering_registry,
                )
            except NumberingSchemeResolutionError as exc:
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
                    ),
                )
            heading_formatter = HeadingFormatter(
                scheme_config,
                mark_generated_numbers=bool(
                    options.get("export_numbering_markers", document_config.get("export_numbering_markers", False))
                ),
            )

        # 4. Parse the DOCX (standard path)
        context.cancellation.check()
        context.progress.report_progress(10.0, "Parsing DOCX structure...")

        try:
            from docwen_core.docx_reader import load_docx_document as _StandardDocument

            _doc = _StandardDocument(input_path, cancel_check=context.cancellation.check)
            metadata, skip_indices = extract_title_metadata(_doc, f"{self._source_stem}.docx")
            locale = str(options.get("locale", "en"))
            yaml_header = build_yaml_header(
                metadata,
                locale=locale,
                yaml_key_labels=options.get("yaml_key_labels", getattr(context, "yaml_key_labels", None)),
            )

            markdown_content, stats = self._parse_docx(
                input_path=input_path,
                context=context,
                remove_numbering=remove_numbering,
                heading_formatter=heading_formatter,
                skip_indices=skip_indices,
            )

            # Prepend YAML front matter to the markdown output
            if yaml_header:
                markdown_content = yaml_header + markdown_content
        except CancellationRequested:
            self._discard_pending_artifacts()
            raise
        except Exception as exc:
            self._discard_pending_artifacts()
            context.logger.error(f"DOCX→MD conversion failed: {exc}")
            from docwen_core.docx_parsing.table_extraction import DocxTableGeometryError
            from docwen_core.models.result import ConversionErrorInfo

            code = "DOCX2MD-PARSE-ERROR"
            location = ""
            if isinstance(exc, DocxTableGeometryError) and exc.code == "alternate_unsupported":
                code = "DOCX-TABLE-ALTERNATE-UNSUPPORTED"
                location = exc.location
            elif isinstance(exc, DocxTableGeometryError) and exc.code == "hmerge_invalid":
                code = "DOCX-TABLE-HMERGE-INVALID"
                location = exc.location

            return ConversionResult(
                task_id=task_id,
                success=False,
                error=ConversionErrorInfo(
                    error_type="conversion_failed",
                    message=str(exc),
                    diagnostic_code=code,
                ),
                diagnostics=[
                    ConversionDiagnostic(
                        level="error",
                        message=f"Failed to parse DOCX: {exc}",
                        code=code,
                        location=location,
                    ),
                ],
            )

        # 5. Write the markdown to staging
        context.cancellation.check()
        context.progress.report_progress(80.0, "Writing Markdown to staging...")

        output_path = context.workspace.create_artifact_path("primary", ".md")
        self._pending_primary_path = output_path
        try:
            with open(output_path, "w", encoding="utf-8", newline="") as f:
                f.write(markdown_content)
        except OSError as exc:
            Path(output_path).unlink(missing_ok=True)
            self._discard_pending_artifacts()
            context.logger.error(f"DOCX→MD write failed: {exc}")
            return ConversionResult(
                task_id=task_id,
                success=False,
                error=ConversionErrorInfo(
                    error_type="conversion_failed",
                    message=f"Failed to write output file: {exc}",
                    diagnostic_code="DOCX2MD-WRITE-ERROR",
                ),
                diagnostics=[
                    ConversionDiagnostic(
                        level="error",
                        message=f"File write error at {output_path}: {exc}",
                        code="DOCX2MD-WRITE-ERROR",
                    ),
                ],
            )

        # 6. Build artifact manifest
        input_basename = os.path.basename(input_path)
        suggested_name = input_basename.rsplit(".", 1)[0] + ".md"

        from docwen_core.models.artifact import ArtifactManifest

        artifact = ArtifactManifest(
            artifact_id=str(uuid.uuid4()),
            kind="primary",
            staging_path=output_path,
            suggested_name=suggested_name,
            media_type="text/markdown",
            metadata={
                "paragraph_count": stats.get("paragraphs", 0),
                "heading_count": stats.get("headings", 0),
                "table_count": stats.get("tables", 0),
                "image_count": stats.get("images", 0),
            },
            is_primary=True,
        )
        note_definition_loss_count = stats.get("note_definition_loss_count", 0)
        if note_definition_loss_count:
            artifact.metadata["note_definition_loss_count"] = note_definition_loss_count
        image_owner_resource_omitted_count = stats.get("image_owner_resource_omitted_count", 0)
        if image_owner_resource_omitted_count:
            artifact.metadata["image_owner_resource_omitted_count"] = image_owner_resource_omitted_count
        preexisting_artifacts = list(getattr(context.workspace, "registered_artifacts", []))
        pending_artifacts = list(self._pending_artifacts)

        # 7. Report completion
        duration_ms = (time.monotonic() - t_start) * 1000.0
        all_diagnostics = [
            ConversionDiagnostic(
                level="info",
                message=(
                    f"Converted DOCX to Markdown: {stats['paragraphs']} paragraphs, "
                    f"{stats['headings']} headings, {stats['tables']} tables"
                ),
                code="DOCX2MD-OK",
            ),
        ]
        losses = LossCollector()
        for loss in self._formula_diagnostics:
            losses.add(loss)
        if note_definition_loss_count and self._note_extractor is not None:
            footnote_loss_count = stats.get("footnote_definition_loss_count", 0)
            endnote_loss_count = stats.get("endnote_definition_loss_count", 0)
            for kind, note_id in self._note_extractor.missing_definitions():
                loss = ConversionLoss(
                    code="DOCX2MD-NOTE-DEFINITION-LOSS",
                    reason=loss_text(
                        self._loss_messages, "note_unreadable_reason", "The referenced note could not be read."
                    )
                    + f" (footnotes={footnote_loss_count}, endnotes={endnote_loss_count})",
                    change=loss_text(
                        self._loss_messages,
                        "note_placeholder",
                        "A visible placeholder definition was retained; check the source document.",
                    ),
                    source_location=f"word/{kind}s.xml:note {note_id}",
                    output_location=f"Markdown {kind} definition",
                )
                losses.add(loss)
                all_diagnostics.append(loss.to_diagnostic(self._loss_messages))
        summary = losses.summary(self._loss_messages)
        if summary is not None:
            all_diagnostics.append(summary)
        all_diagnostics.extend(
            ConversionDiagnostic(
                level="warning", message=message, code="DOCX2MD-TABLE-ROLES-STALE", location="word/document.xml"
            )
            for message in self._table_role_diagnostics
        )
        all_diagnostics.extend(loss.to_diagnostic(self._loss_messages) for loss in self._formula_diagnostics)
        all_diagnostics.extend(
            ConversionDiagnostic(
                level="warning",
                message=message,
                code=code,
                location=location,
            )
            for code, message, location in self._resolved_v4_diagnostics + self._projection_diagnostics
        )
        if image_owner_resource_omitted_count:
            all_diagnostics.append(
                ConversionDiagnostic(
                    level="warning",
                    message=f"Kept {image_owner_resource_omitted_count} image position(s) without image data.",
                    code="DOCX2MD-IMAGE-OWNER-RESOURCE-OMITTED",
                    artifact_id=artifact.artifact_id,
                )
            )

        result = ConversionResult(
            task_id=task_id,
            success=True,
            artifacts=[artifact, *preexisting_artifacts, *pending_artifacts],
            diagnostics=all_diagnostics,
            error=None,
            metrics=ConversionMetrics(
                duration_ms=duration_ms,
                input_bytes=os.path.getsize(input_path) if os.path.isfile(input_path) else 0,
                output_bytes=len(markdown_content.encode("utf-8")),
                extra=stats,
            ),
        )
        try:
            context.progress.report_artifact_ready(artifact.artifact_id, suggested_name)
            context.progress.report_progress(100.0, "Conversion complete")
            context.logger.info(
                f"DOCX→MD complete: {stats['paragraphs']} paragraphs, "
                f"{stats['headings']} headings, {stats['tables']} tables, "
                f"{stats['images']} images"
            )
        except Exception:
            Path(output_path).unlink(missing_ok=True)
            self._discard_pending_artifacts()
            raise
        context.workspace.add_artifact(artifact)
        for pending in pending_artifacts:
            context.workspace.add_artifact(pending)
        self._pending_artifacts.clear()
        self._pending_primary_path = None
        return result

    # ── Internal parsing ────────────────────────────────────────────

    def _parse_docx(
        self,
        input_path: str,
        context: PluginExecutionContext,
        remove_numbering: bool = False,
        heading_formatter: Any = None,
        skip_indices: set | None = None,
    ) -> tuple[str, dict[str, int]]:
        """Parse a DOCX file and return (markdown_text, stats_dict).

        Iterates over the document body in document order, processing
        paragraphs (including those inside SDT containers) and tables.
        Uses python-docx Paragraph objects for correct text extraction.

        Images embedded in the DOCX are extracted to request-owned staging
        when recognition or preservation needs them. Only
        ``to_md_keep_images=True`` exports those bytes as image artifacts.

        Args:
            skip_indices: Optional set of paragraph indices to skip in the
                body — used to avoid duplicating Title/Subtitle paragraphs
                that were already consumed as YAML front matter metadata.
        """
        if not self._request_policy_resolved:
            self._apply_request_policy(build_docx_markdown_request_policy(context, context.request.options))

        skip = skip_indices or set()

        from docwen_core.docx_reader import load_docx_document as Document

        doc = Document(input_path, cancel_check=context.cancellation.check)
        from docwen_core.docx_table_roles import recover_table_roles

        self._resolved_v4_recovery = ResolvedNumberingV4Recovery.load_if_present(input_path, doc)
        if self._resolved_v4_recovery is None:
            if not self._resolved_v4_diagnostics:
                self._semantic_v3_recovery = DocxSemanticsV3Recovery.load(input_path, doc)
        else:
            self._semantic_v3_recovery = self._resolved_v4_recovery
        self._table_role_diagnostics.extend(
            recover_table_roles(Path(input_path), doc, role_overrides=self._table_role_overrides)
        )
        lines: list[str] = []
        exact_fenced_fragments: dict[str, str] = {}

        omitted_fences: set[str] = set()

        def _append_exact_fenced_fragment(authored: str, *, omitted: bool, quote_level: int) -> None:
            token = f"\0DOCWEN-FENCED-SOURCE-{len(exact_fenced_fragments):08d}\0"
            if token in authored:
                raise ValueError("fenced source collides with the internal recovery token")
            if omitted:
                omitted_fences.add(token)
            exact_fenced_fragments[token] = authored
            lines.extend((MarkdownFragment(token, quote=("", quote_level) if quote_level else None), ""))

        stats: dict[str, int] = {
            "paragraphs": 0,
            "headings": 0,
            "tables": 0,
            "images": 0,
            "image_owner_resource_omitted_count": 0,
        }

        # List detection and numbering infrastructure
        from docwen_core.docx_parsing.list_processing import ListCounterManager
        from docwen_core.docx_parsing.numbering_index import NumberingIndex

        numbering_index = NumberingIndex(doc)
        self._ordinary_container_list_bindings = ordinary_container_list_bindings(doc)
        list_counter = ListCounterManager()

        # Border group tracker for paragraph-border → horizontal-rule
        from docwen_core.docx_parsing.break_utils import BorderGroupTracker

        border_tracker = BorderGroupTracker(separator=self._horizontal_rule_separator)

        # Code-block accumulator for progressive code-block detection
        from docwen_core.docx_parsing.format_features import CodeBlockAccumulator

        code_block_acc = CodeBlockAccumulator(indent_spaces=self._list_indent_spaces)

        options = context.request.options
        self._extensions = resolve_markdown_extensions(options, context.config, direction="output")
        preserve_resources = bool(options.get("to_md_keep_images", True))
        recognize_text = bool(options.get("to_md_enable_ocr", False))
        process_images = preserve_resources or recognize_text
        heading_cleanup_rules = getattr(context, "heading_cleanup_rules", ()) or ()

        style_detector_config = self._request_policy.style_detector
        export_modes = self._request_policy.resolve_export_modes()

        # OCR placement and per-document image counter for stable sidecar naming
        ocr_placement: str = export_modes["ocr_placement_mode"]
        table_merge_strategy: str = export_modes["table_merge_export_strategy"]
        ocr_language = str(options.get("ocr_language") or "auto")
        current_locale = str(options.get("locale") or "zh_CN")
        _main_stem = self._source_stem or Path(input_path).stem

        # Build a lookup from XML paragraph element to Paragraph object
        # so we can use python-docx's high-level API for text extraction
        from docx.oxml.ns import qn

        flow = DocxFlow(doc, self._projection_diagnostics)
        para_by_element = flow.paragraphs
        skipped_paragraphs = {para._p for i, para in enumerate(doc.paragraphs) if i in skip}
        body_elements = list(flow.body(self._semantic_v3_recovery.logical_body_elements(doc)))

        def is_image_caption_carrier(element: Any) -> bool:
            return element.tag == qn("w:p") and (
                resource_less_image_marker(element) is not None
                or any(has_image_relationship(item) for item in visible_pictures(element))
            )

        if preserve_resources and export_modes["image_extraction_mode"] == "omit":
            for element in body_elements:
                caption = self._semantic_v3_recovery.caption_for_object(element)
                anchor_groups = self._semantic_v3_recovery.ordinary_anchor_groups(element)
                if (caption is not None and is_image_caption_carrier(element)) or any(
                    group.anchor.block_kind == "image" for group in anchor_groups
                ):
                    raise ValueError("image_mode=omit cannot preserve an authenticated DOCX image owner")
        semantic_bookmark_inventory = build_docx_bookmark_inventory(doc)
        self._semantic_bookmark_inventory = semantic_bookmark_inventory
        self._heading_navigation = HeadingNavigationIndex(doc, semantic_bookmark_inventory)
        semantic_caption_by_object_index: dict[int, Any] = {}
        semantic_table_captions: dict[str, tuple[int, Any]] = {}
        semantic_caption_indices: set[int] = set()
        for caption_index, element in enumerate(body_elements):
            tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag
            if tag != "p":
                continue
            caption = extract_semantic_caption(
                element,
                bookmark_inventory=semantic_bookmark_inventory,
            )
            if caption is None:
                continue
            object_index = None
            if caption.kind == "table" and caption.target_id is not None:
                semantic_table_captions[caption.target_id] = (caption_index, caption)
            elif caption.kind == "figure" and caption_index > 0:
                previous = body_elements[caption_index - 1]
                if is_image_caption_carrier(previous):
                    object_index = caption_index - 1
            if object_index is not None:
                semantic_caption_by_object_index[object_index] = caption
                semantic_caption_indices.add(caption_index)

        for object_index, element in enumerate(body_elements):
            tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag
            if tag != "tbl":
                continue
            target_id = extract_object_target(
                element,
                bookmark_inventory=semantic_bookmark_inventory,
            )
            if target_id is None or target_id not in semantic_table_captions:
                continue
            caption_index, caption = semantic_table_captions[target_id]
            semantic_caption_by_object_index[object_index] = caption
            semantic_caption_indices.add(caption_index)

        if not self._extensions.captions_references:
            semantic_caption_by_object_index.clear()
            semantic_caption_indices.clear()
            if self._semantic_v3_recovery.recovered_captions:
                self._record_extension_loss(
                    "captions_references", "Captions and cross-references were exported as visible text."
                )
        total_elements = len(body_elements) if body_elements else 1
        active_list_context_level: int | None = None
        rendered_list: tuple[tuple[str, ...], int] | None = None

        def belongs_to_active_list(groups: tuple[Any, ...]) -> bool:
            return rendered_list is not None and any(group.anchor.source_id in rendered_list[0] for group in groups)

        def _v3_caption_declaration(caption: Any) -> str:
            keyword = {
                "figure": "Figure",
                "table": "Table",
                "equation": "Equation",
                "code_block": "Code",
            }[caption.kind]
            declaration = f"{keyword}:"
            if caption.title:
                declaration += f" {caption.title}"
            if caption.source_id is not None:
                declaration += f" ^{caption.source_id}"
            owners = self._semantic_v3_recovery.ordinary_anchor_groups(caption.caption_element)
            prefix = _nested_ordinary_anchor_marker_prefix(
                tuple(
                    group
                    for group in owners
                    if group.anchor.block_kind in {"block_quote", "callout", "list", "list_item"}
                )
            )
            return _container_line(prefix, declaration)

        body_indexes = {child: i for i, child in enumerate(body_elements)}
        references: dict[int, str] = {}
        detached_sidecars: dict[int, str] = {}
        native_images: dict[int, Any] = {}
        verified_images: set[tuple[bytes, str]] = set()
        from docx.opc.constants import RELATIONSHIP_TYPE as RT

        from docwen_core.embedded_image import EmbeddedImageError, verify_embedded_image

        def read_picture(
            parent: Any, node: Any, occurrence: int, source: SemanticDocxSource, part: Any, click_target: str
        ) -> SemanticImage:
            native_images[occurrence] = node
            keep_owner = self._semantic_v3_recovery.caption_for_object(parent) is not None or any(
                group.anchor.block_kind == "image"
                for group in self._semantic_v3_recovery.ordinary_anchor_groups(parent)
            )
            if node.tag == qn("w:sdt"):
                references[occurrence] = RESOURCELESS_IMAGE_CARRIER
                stats["image_owner_resource_omitted_count"] += 1
                return SemanticImage(occurrence, source=source)
            relation = part.rels.get(source.relationship_id or "")
            embedded = relation is not None and not relation.is_external and relation.reltype == RT.IMAGE
            if not process_images and not keep_owner:
                if not embedded:
                    context.progress.report_diagnostic(
                        "warning",
                        "A non-embedded or missing image was omitted.",
                        code="DOCX-IMAGE-OMITTED",
                        location=f"image {occurrence}",
                    )
                return SemanticImage(occurrence, ocr=SemanticOCR("not_requested"), source=source)
            if not embedded or relation is None:
                raise ValueError(f"Image {occurrence} requires an embedded image relationship")
            media = relation.target_part
            payload = media.blob
            identity = (payload, media.content_type)
            if identity not in verified_images:
                try:
                    verify_embedded_image(payload, media.content_type, check=context.cancellation.check)
                except EmbeddedImageError as exc:
                    raise ValueError(f"Image {occurrence} {exc}") from exc
                verified_images.add(identity)
            refs, infos = self._process_images_for_output(
                node,
                part,
                context,
                prefer_source_names=keep_owner or body_indexes.get(parent) in semantic_caption_by_object_index,
                preserve_resources=preserve_resources,
                preserve_owner=keep_owner,
            )
            if len(infos) != 1:
                raise ValueError(f"Image {occurrence} has no supported embedded resource")
            info = infos[0]
            if preserve_resources:
                stats["images"] += 1
            elif keep_owner:
                stats["image_owner_resource_omitted_count"] += 1
            try:
                result = SemanticOCR("not_requested")
                if recognize_text:
                    linked = _image_is_inside_hyperlink(info)
                    result, sidecar = self._ocr_per_image(
                        "" if keep_owner or linked else refs[0],
                        info,
                        _main_stem,
                        occurrence,
                        ocr_placement,
                        context,
                        ocr_language=ocr_language,
                        current_locale=current_locale,
                    )
                    if sidecar and not keep_owner:
                        if not linked:
                            refs[0] = sidecar
                        elif not refs[0]:
                            # The image has no visible link label. Project the fragment
                            # as a child of this block, outside the original hyperlink.
                            detached_sidecars[occurrence] = sidecar
                ref = self._inline_image_reference(refs[0])
                if click_target and ref:
                    from docwen_plugin_document.shared.markdown_runs import markdown_link_destination

                    ref = f"[{ref}]({markdown_link_destination(click_target)})"
                references[occurrence] = ref
                extent = next(
                    (
                        el.find(qn("wp:extent"))
                        for el in node.iterancestors()
                        if el.tag in (qn("wp:inline"), qn("wp:anchor"))
                    ),
                    None,
                )

                def dimension(name: str) -> float | None:
                    value = extent.get(name, "") if extent is not None else ""
                    return int(value) / 9525 if value.isdecimal() and len(value) < 16 and int(value) > 0 else None

                return SemanticImage(
                    occurrence,
                    info.alt,
                    Path(info.path).name if preserve_resources else None,
                    dimension("cx"),
                    dimension("cy"),
                    result,
                    source,
                )
            finally:
                if not preserve_resources:
                    self._discard_unpreserved_images(infos)

        content = DocxContent(input_path, flow, numbering_index, self, read_picture, context.cancellation.check)
        document = content.read(body_indexes)

        def recognition_blocks(block: SemanticBlock) -> list[str]:
            if ocr_placement == "main_md":
                return primary_blocks(
                    block, self._request_policy.ocr_blockquote_title, table_merge_strategy, context.progress
                )
            return [
                detached_sidecars[image.occurrence]
                for image, _ in images(block)
                if image.occurrence in detached_sidecars
            ]

        def render_note_image(element: Any, part: Any, after: list[str]) -> str:
            block = content.note_drawing(element, part)
            if not block.inlines:
                self._projection_diagnostics.append(
                    (
                        "DOCX-NOTE-IMAGE-UNSUPPORTED",
                        "Note drawing has no supported image.",
                        f"{part.partname}:{element.getroottree().getpath(element)}",
                    )
                )
            after.extend(recognition_blocks(block))
            return "".join(references.get(image.occurrence, "") for image, _ in images(block))

        # Note extractor for inline references and definitions block
        from docwen_plugin_document.shared.note_extraction import NoteExtractor

        self._note_extractor = NoteExtractor(
            doc,
            input_path,
            typed_endnotes=self._extensions.typed_endnotes,
            preserve_formatting=self._preserve_formatting,
            syntax_config=self._syntax_for_rendering(),
            style_detector_config=self._request_policy.style_detector,
            math_renderer=self._render_formula,
            image_renderer=render_note_image,
            diagnostics=self._projection_diagnostics,
            missing_placeholder=loss_text(
                self._loss_messages, "note_placeholder", "[Note could not be read; check the source document]"
            ),
        )
        if self._note_extractor.endnotes and not self._extensions.typed_endnotes:
            self._record_extension_loss("typed_endnotes", "Endnotes were exported as ordinary Markdown footnotes.")

        for block in leaves(document.blocks):
            child = content.native(block)
            idx = body_indexes[child]
            self._inline_image_refs = {
                native_images[image.occurrence]: references.get(image.occurrence, "") for image, _ in images(block)
            }
            recognition = recognition_blocks(block)
            parent = content.index.parent_of(block)
            quote_level = 0
            list_owner = None
            while parent is not None:
                if isinstance(parent, SemanticQuote):
                    quote_level += 1
                elif isinstance(parent, SemanticList) and list_owner is None:
                    list_owner = parent
                parent = content.index.parent_of(parent)
            # Check cancellation periodically
            if idx % 10 == 0:
                context.cancellation.check()
                progress = 10.0 + 60.0 * (idx / max(total_elements, 1))
                context.progress.report_progress(progress, f"Processing element {idx + 1}/{total_elements}")

            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

            if self._extensions.captions_references and self._semantic_v3_recovery.is_caption_element(child):
                recovered_caption = self._semantic_v3_recovery.caption_for_element(child)
                if recovered_caption is not None and not recovered_caption.object_elements:
                    lines.extend((_v3_caption_declaration(recovered_caption), ""))
                # Figure captions follow their native carrier physically. A
                # container that ends here still needs its source anchor even
                # though the caption declaration was emitted with the object.
                anchor_groups = self._semantic_v3_recovery.ordinary_anchor_groups(child)
                for group_position, group in enumerate(anchor_groups):
                    if group.index == len(group.elements) - 1:
                        prefix = _nested_ordinary_anchor_marker_prefix(anchor_groups[group_position + 1 :])
                        if ">" in prefix:
                            lines.append(_container_line(prefix))
                        lines.extend(("", _container_line(prefix, "^" + group.anchor.source_id), ""))
                continue

            v3_caption = (
                self._semantic_v3_recovery.caption_for_object(child) if self._extensions.captions_references else None
            )
            if v3_caption is not None:
                lines.extend((_v3_caption_declaration(v3_caption), ""))

            if tag == "p":
                if idx in semantic_caption_indices:
                    continue
                # YAML consumed only paragraph text. Keep native pictures,
                # their links and their OCR at the original body position.
                if child in skipped_paragraphs:
                    if self._inline_image_refs:
                        from docwen_plugin_document.shared.markdown_runs import render_paragraph_runs

                        media_text = render_paragraph_runs(
                            para_by_element[id(child)],
                            preserve_formatting=False,
                            syntax_config=self._syntax_for_rendering(),
                            image_renderer=self._render_inline_images,
                            text_transform=lambda _: "",
                            math_renderer=lambda _: "",
                            navigation=self._heading_navigation,
                        ).strip()
                        if media_text:
                            lines.extend((media_text, ""))
                        _append_ocr_blocks(lines, recognition, prefix="")
                    continue
                para = para_by_element.get(id(child))
                anchor_groups = self._semantic_v3_recovery.ordinary_anchor_groups(child)
                list_item_level = self._paragraph_list_item_level(para, numbering_index)
                continuation_list_level = (
                    active_list_context_level
                    if (
                        list_item_level is None
                        and active_list_context_level is not None
                        and (belongs_to_active_list(anchor_groups) or self._is_list_continuation_paragraph(para))
                    )
                    else None
                )
                semantic_caption = semantic_caption_by_object_index.get(idx)
                if semantic_caption is not None:
                    declaration = (
                        ":" if semantic_caption.source_form == "shorthand" else f"{semantic_caption.kind.title()}:"
                    )
                    lines.append(f"{declaration} {semantic_caption.content} {{#{semantic_caption.target_id}}}")
                    lines.append("")
                exact_fenced_source = block.value if isinstance(block, SemanticRaw) else None
                if exact_fenced_source is not None:
                    if code_block_acc.in_code_block:
                        code_markdown = code_block_acc.finalize()
                        if code_markdown:
                            lines.extend((code_markdown, ""))
                    _append_exact_fenced_fragment(
                        exact_fenced_source,
                        omitted=self._semantic_v3_recovery.fenced_source_omits_closer(child),
                        quote_level=quote_level,
                    )
                    nested_prefix: str | None = None
                    for group_position, group in enumerate(anchor_groups):
                        if (
                            group.anchor.block_kind not in {"paragraph", "image", "list_item"}
                            and group.index == len(group.elements) - 1
                        ):
                            if group_position < len(anchor_groups) - 1:
                                if nested_prefix is None:
                                    nested_prefix = _authenticated_fenced_closing_prefix(exact_fenced_source)
                                if not nested_prefix:
                                    raise ValueError("nested fenced anchor has no authenticated container prefix")
                                blank_container = nested_prefix.rstrip(" \t")
                                if blank_container:
                                    if not lines or lines[-1] != "":
                                        raise ValueError("nested fenced anchor lost its canonical separator slot")
                                    lines[-1] = _container_line(nested_prefix)
                                lines.extend((_container_line(nested_prefix, "^" + group.anchor.source_id), ""))
                            else:
                                lines.extend((f"^{group.anchor.source_id}", ""))
                    stats["paragraphs"] += 1
                    if list_item_level is not None:
                        active_list_context_level = list_item_level
                        rendered_list = None
                    elif continuation_list_level is None:
                        active_list_context_level = None
                        rendered_list = None
                    continue
                closes_container = any(
                    group.anchor.block_kind not in {"paragraph", "image", "list_item"}
                    and group.index == len(group.elements) - 1
                    for group in anchor_groups
                )
                anchor_group = anchor_groups[0] if anchor_groups else None
                is_image_caption = v3_caption is not None and is_image_caption_carrier(child)
                preserve_image_owner = is_image_caption or (
                    anchor_group is not None and anchor_group.anchor.block_kind == "image"
                )
                img_refs = list(self._inline_image_refs.values())
                if preserve_image_owner and len(img_refs) != 1:
                    raise ValueError("an authenticated image owner must recover exactly one image")
                layout = ParagraphLayout(recognition, quote_level=quote_level, list_owner=list_owner)
                if anchor_group is not None and anchor_group.anchor.block_kind == "image":
                    layout.image_anchor = anchor_group.anchor.source_id
                trailing_separators: list[str] = []
                para_lines, para_stats = self._process_paragraph(
                    child,
                    para_by_element,
                    remove_numbering=remove_numbering,
                    heading_cleanup_rules=heading_cleanup_rules,
                    heading_formatter=heading_formatter,
                    numbering_index=numbering_index,
                    list_counter=list_counter,
                    border_tracker=border_tracker,
                    code_block_acc=code_block_acc,
                    style_detector_config=style_detector_config,
                    continuation_list_level=continuation_list_level,
                    continuation_list_marker_width=rendered_list[1]
                    if continuation_list_level is not None and rendered_list
                    else None,
                    diagnostic_sink=context.progress,
                    diagnostic_location=f"document.xml body element {idx}",
                    post_anchor_separators=trailing_separators if closes_container else None,
                    layout=layout,
                )
                if layout.image_anchor:
                    raise ValueError("an authenticated image anchor has no visible image reference")
                lines.extend(para_lines)
                _append_ocr_blocks(lines, layout.after, prefix=layout.continuation)
                self._inline_image_refs = {}
                if list_item_level is not None:
                    active_list_context_level = list_item_level
                    rendered_list = (
                        _rendered_list_owner_ids(anchor_groups, para, para_by_element, numbering_index),
                        layout.marker_width or self._list_indent_spaces,
                    )
                elif continuation_list_level is None:
                    active_list_context_level = None
                    rendered_list = None
                for group_position, group in enumerate(anchor_groups):
                    if (
                        group.anchor.block_kind not in {"paragraph", "image", "list_item"}
                        and group.index == len(group.elements) - 1
                    ):
                        if code_block_acc.in_code_block:
                            code_markdown = code_block_acc.finalize()
                            if code_markdown:
                                lines.extend((code_markdown, ""))
                        marker_prefix = _nested_ordinary_anchor_marker_prefix(
                            anchor_groups[group_position + 1 :], rendered_list=rendered_list
                        )
                        blank_container = _container_line(marker_prefix)
                        if ">" in blank_container:
                            lines.append(blank_container)
                        lines.extend((_container_line(marker_prefix, "^" + group.anchor.source_id), ""))
                if trailing_separators:
                    remaining_containers = tuple(
                        group
                        for group in anchor_groups
                        if group.anchor.block_kind in {"block_quote", "callout", "list", "list_item"}
                        and group.index < len(group.elements) - 1
                    )
                    separator_prefix = _nested_ordinary_anchor_marker_prefix(
                        remaining_containers, rendered_list=rendered_list
                    )
                    blank_container = _container_line(separator_prefix)
                    for separator in trailing_separators:
                        if blank_container:
                            lines.append(blank_container)
                        lines.extend((_container_line(separator_prefix, separator), blank_container))
                stats["paragraphs"] += para_stats.get("paragraphs", 0)
                stats["headings"] += para_stats.get("headings", 0)
            elif tag == "tbl":
                semantic_caption = semantic_caption_by_object_index.get(idx)
                if semantic_caption is not None:
                    declaration = (
                        ":" if semantic_caption.source_form == "shorthand" else f"{semantic_caption.kind.title()}:"
                    )
                    lines.append(f"{declaration} {semantic_caption.content} {{#{semantic_caption.target_id}}}")
                    lines.append("")
                effective_table_merge_strategy = "marker" if semantic_caption is not None else table_merge_strategy
                table_list_context_level = (
                    active_list_context_level
                    if active_list_context_level is not None and self._table_has_extra_list_indent(child)
                    else None
                )
                table_ocr = recognition
                assert isinstance(block, SemanticTable)
                tbl_lines, tbl_images = self._process_table(
                    child,
                    para_by_element,
                    table_merge_strategy=effective_table_merge_strategy,
                    content=content,
                    table=block,
                    list_counter=list_counter,
                )
                if semantic_caption is not None or self._extensions.structural_tables:
                    metadata = content.table_metadata[child]
                    attributes = (
                        [f"header-rows={metadata.header_rows}", f"header-cols={metadata.header_columns}"]
                        if semantic_caption is not None
                        else []
                    )
                    if metadata.repeat_header == "always":
                        attributes.append("repeat-header=true")
                    elif metadata.repeat_header == "never":
                        attributes.append("repeat-header=false")
                    if attributes:
                        attribute_line = "{" + " ".join(attributes) + "}"
                        if tbl_lines and tbl_lines[-1] == "":
                            tbl_lines.insert(-1, attribute_line)
                        else:
                            tbl_lines.extend([attribute_line, ""])
                anchor_groups = self._semantic_v3_recovery.ordinary_anchor_groups(child)
                # A proven table continuation may have no native table indent.
                # Its table, marker and deferred OCR share the enclosing item's layout.
                authenticated_list = belongs_to_active_list(anchor_groups)
                container_prefix = _nested_ordinary_anchor_marker_prefix(
                    tuple(
                        group
                        for group in anchor_groups
                        if group.anchor.block_kind in {"block_quote", "callout", "list", "list_item"}
                    ),
                    rendered_list=rendered_list,
                )
                table_indent = ""
                if table_list_context_level is not None and not authenticated_list:
                    marker_width = rendered_list[1] if rendered_list else self._list_indent_spaces
                    table_indent = " " * (self._list_indent_spaces * table_list_context_level + marker_width)
                    tbl_lines = [f"{table_indent}{line}" if line else line for line in tbl_lines]
                    if ">" not in container_prefix:
                        container_prefix = ""
                if container_prefix:
                    tbl_lines[:] = [_container_line(container_prefix, line) for line in tbl_lines]
                table_ocr_prefix = container_prefix + table_indent
                for group_position, group in enumerate(anchor_groups):
                    if group.index == len(group.elements) - 1:
                        # The table ID must immediately follow the table. OCR sits
                        # after that ID, inside any enclosing list or quote.
                        if group.anchor.block_kind != "table" and table_ocr:
                            _append_ocr_blocks(tbl_lines, table_ocr, prefix=table_ocr_prefix)
                            table_ocr.clear()
                        marker_prefix = _nested_ordinary_anchor_marker_prefix(
                            anchor_groups[group_position + 1 :], rendered_list=rendered_list
                        )
                        blank_container = _container_line(marker_prefix)
                        if ">" in blank_container:
                            tbl_lines.append(blank_container)
                        tbl_lines.extend(("", _container_line(marker_prefix, "^" + group.anchor.source_id), ""))
                _append_ocr_blocks(tbl_lines, table_ocr, prefix=table_ocr_prefix)
                lines.extend(tbl_lines)
                stats["tables"] += 1
                stats["images"] += tbl_images
                if table_list_context_level is None and not authenticated_list:
                    active_list_context_level = None
                    rendered_list = None

        # Finalize code block accumulator — emit closing fence if open
        cb_final = code_block_acc.finalize()
        if cb_final:
            lines.append(cb_final)
            lines.append("")

        # Finalize border tracker — emit closing separator if still in group
        final_sep = border_tracker.finalize()
        if final_sep:
            lines.append(final_sep)
            lines.append("")

        # Normalize native block boundaries without merging quote paragraphs.
        #  - Consecutive list items, including those in a quote → single newline.
        #  - Consecutive quotes → an empty line at their common quote depth.
        #    This ends the native paragraph without closing a shared container
        #    or treating a shallower quote as lazy continuation of a deeper one.
        #  - Other block boundaries → blank line separator
        def _quote_owner(fragment: str) -> tuple[str, int] | None:
            return fragment.quote if isinstance(fragment, MarkdownFragment) else None

        def _list_item(fragment: str) -> bool:
            return isinstance(fragment, MarkdownFragment) and fragment.list_item

        normalized: list[str] = []
        prev_blank = False
        for line in lines:
            is_blank = line.strip() == ""

            if is_blank:
                prev_blank = True
                continue  # defer blank — decide when next non-blank arrives

            if prev_blank and normalized:
                previous = normalized[-1]
                previous_quote, current_quote = _quote_owner(previous), _quote_owner(line)
                if previous in omitted_fences:
                    # A quoted blank would continue the open code block.
                    normalized.append("")
                elif previous_quote is not None and current_quote is not None and previous_quote[0] == current_quote[0]:
                    common_prefix = current_quote[0] + ">" * min(previous_quote[1], current_quote[1])
                    # A fenced block establishes its own boundary, and list
                    # siblings at the same quote depth stay a tight list.
                    compact = previous_quote == current_quote and (
                        previous in exact_fenced_fragments
                        or line in exact_fenced_fragments
                        or (_list_item(previous) and _list_item(line))
                    )
                    # A structural quote-blank already supplied by the native
                    # container/anchor walker provides the same boundary.
                    if (
                        not compact
                        and previous.strip() != common_prefix.strip()
                        and line.strip() != common_prefix.strip()
                    ):
                        normalized.append(common_prefix)
                elif not (_list_item(previous) and _list_item(line)):
                    normalized.append("")

            normalized.append(line)
            prev_blank = False

        # Append note definitions block if notes exist
        definitions = self._note_extractor.build_definitions_block()
        if definitions:
            if normalized and normalized[-1] in omitted_fences:
                # Keep the raw EOF terminal, including when earlier segments own notes.
                normalized[-1:-1] = [*definitions.splitlines(), ""]
            else:
                normalized.append("")
                normalized.extend(definitions.splitlines())

        note_losses = self._note_extractor.definition_loss_counts()
        note_definition_loss_count = sum(note_losses.values())
        if note_definition_loss_count:
            stats["footnote_definition_loss_count"] = note_losses["footnotes"]
            stats["endnote_definition_loss_count"] = note_losses["endnotes"]
            stats["note_definition_loss_count"] = note_definition_loss_count

        markdown = "\n".join(normalized).strip() + "\n"
        for token, authored in exact_fenced_fragments.items():
            needle = token + "\n"
            if markdown.count(needle) != 1:
                raise ValueError("fenced source recovery token lost its unique output position")
            if token in omitted_fences and not markdown.endswith(needle) and not authored.endswith(("\r", "\n")):
                # The original segment had no EOL. Retain a separate line for
                # the inter-block separator without manufacturing a closer.
                authored += "\n"
            markdown = markdown.replace(needle, authored, 1)
        if any(token in markdown for token in exact_fenced_fragments):
            raise ValueError("fenced source recovery left an internal token in output")
        return markdown, stats

    def _process_paragraph(
        self,
        para_element: Any,
        para_by_element: dict[int, Any],
        remove_numbering: bool = False,
        heading_formatter: Any = None,
        numbering_index: Any = None,
        list_counter: Any = None,
        border_tracker: Any = None,
        code_block_acc: Any = None,
        style_detector_config: Any = None,
        continuation_list_level: int | None = None,
        continuation_list_marker_width: int | None = None,
        heading_cleanup_rules: Any = (),
        diagnostic_sink: Any = None,
        diagnostic_location: str = "",
        post_anchor_separators: list[str] | None = None,
        layout: ParagraphLayout | None = None,
    ) -> tuple[list[str], dict[str, int]]:
        """Process a single ``<w:p>`` element.

        Uses python-docx's ``Paragraph`` object when available for
        correct text extraction (handles field codes, SDT content,
        and complex run structures).  Integrates break detection,
        style-driven code/quote blocks, gray-shading fallback, and
        pStyle-based numbering resolution.

        Returns (list_of_markdown_lines, stats_dict).
        """

        lines: list[str] = []
        stats: dict[str, int] = {"paragraphs": 0, "headings": 0}

        # Get the Paragraph object for proper text extraction
        para = para_by_element.get(id(para_element))

        layout = layout or ParagraphLayout()

        def _append_paragraph_line(line: str) -> None:
            if layout.image_anchor:
                # A generated image paragraph can end with a native line
                # break. The inline anchor belongs before that break.
                carrier = line.rstrip()
                line = f"{carrier} ^{layout.image_anchor}{line[len(carrier) :]}"
                layout.image_anchor = None
            lines.append(MarkdownFragment(line, quote=layout.quote, list_item=bool(layout.marker_width)))

        # The shared renderer owns the visible XML projection. An empty
        # projection is a valid result (for example an all-hidden paragraph).
        visible_paragraph_text = self._extract_paragraph_text_formatted(
            para if para is not None else para_element,
            preserve_formatting=False,
            style_detector_config=style_detector_config,
            escape_literal_text=False,
        )
        paragraph_text = visible_paragraph_text.strip()
        semantic_bookmark_inventory = self._semantic_bookmark_inventory
        semantic_reference_text = self._semantic_v3_recovery.render_paragraph_text(
            para_element, emit_references=self._extensions.captions_references
        )
        if (
            self._extensions.captions_references
            and semantic_reference_text is None
            and semantic_bookmark_inventory is not None
        ):
            semantic_reference_text = render_semantic_reference_text(
                para_element,
                bookmark_inventory=semantic_bookmark_inventory,
            )
        if semantic_reference_text is not None:
            semantic_reference_text = self._extract_paragraph_text_formatted(
                para if para is not None else para_element,
                preserve_formatting=False,
                style_detector_config=style_detector_config,
                escape_literal_text=False,
                reference_spans=self._paragraph_reference_spans(para_element),
            )
            paragraph_text = semantic_reference_text.strip()
        # ── 0. Page/section break detection ─────────────────────────
        from docwen_core.docx_parsing.break_utils import (
            detect_all_breaks,
            detect_horizontal_rule,
            extract_paragraph_border_info,
        )

        all_breaks: list[tuple[str, str]] = []
        if para is not None:
            all_breaks = detect_all_breaks(para)
        has_page_break = any(b[0] == "page" for b in all_breaks)
        has_section_break = any(b[0] == "section" for b in all_breaks)

        # ── 1. Border group tracking ────────────────────────────────
        if para is not None and border_tracker is not None:
            border_info = extract_paragraph_border_info(para)
            standalone_rule = detect_horizontal_rule(para)
            for sep in border_tracker.process_paragraph({} if standalone_rule else border_info):
                lines.append(sep)
                lines.append("")
            if standalone_rule and self._horizontal_rule_separator:
                # The current native paragraph owns this rule's position,
                # including immediately before a table or at document end.
                lines.append(self._horizontal_rule_separator)
                lines.append("")

        # ── 2. Get paragraph style name ─────────────────────────────
        style_name = ""
        if para is not None and para.style is not None:
            style_name = para.style.name or ""
        owned_heading_level = self._semantic_v3_recovery.heading_level(para_element)
        if owned_heading_level is None:
            direct_outline = para_element.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}")
            if direct_outline is not None and direct_outline.get(qn("w:val")) in {str(level) for level in range(9)}:
                owned_heading_level = int(direct_outline.get(qn("w:val"))) + 1

        # ── 3. Style-driven code-block / quote detection ────────────
        from docwen_core.docx_parsing.format_features import (
            StyleDetectorConfig,
            detect_full_paragraph_run_style,
            detect_paragraph_style_type,
            has_paragraph_gray_shading,
        )

        style_type, style_value = (
            detect_paragraph_style_type(para, config=style_detector_config)
            if para is not None and owned_heading_level is None
            else (None, None)
        )
        # Existing authenticated ordinary-anchor groups can reliably identify
        # quote prose and list continuations with retained semantic styles.
        # Anonymous documents continue through the ordinary style mapper.
        if style_type is None and para is not None and owned_heading_level is None:
            owners = self._semantic_v3_recovery.ordinary_anchor_groups(para_element)
            quote_depth = sum(group.anchor.block_kind in {"block_quote", "callout"} for group in owners)
            if quote_depth:
                from docwen_core.docx_parsing.format_features import extract_outline_level

                if extract_outline_level(para) is None:
                    style_type, style_value = "quote", quote_depth
        if layout.quote_level and style_type is None and owned_heading_level is None:
            style_type, style_value = "quote", layout.quote_level
        paragraph_list_context_level = self._paragraph_list_context_level(para, numbering_index)
        if paragraph_list_context_level == 0 and continuation_list_level is not None:
            paragraph_list_context_level = continuation_list_level + 1

        def _append_block_separator(separator: str, *, indent: str = "", destination: list[str] | None = None) -> None:
            """Emit a native separator without detaching a closing source ID."""
            if not separator:
                return
            if destination is not None:
                # Placement belongs to the body walker after it has emitted
                # closing source IDs. Do not retain an already-closed path.
                destination.append(separator)
                return
            if lines and lines[-1] != "":
                lines.append("")
            lines.append(f"{indent}{separator}" if indent else separator)
            lines.append("")

        def _accumulate_code_paragraph() -> None:
            """Accumulate one code paragraph, closing fences at page breaks."""
            if has_page_break and para is not None:
                code_parts = self._render_page_break_parts(
                    para,
                    preserve_formatting=False,
                    preserve_whitespace=True,
                    literal_text=True,
                    style_detector_config=style_detector_config,
                )
                for part_type, part in code_parts:
                    if part_type == "separator":
                        if code_block_acc is not None and code_block_acc.in_code_block:
                            code_markdown = code_block_acc.finalize()
                            if code_markdown:
                                lines.append(code_markdown)
                                lines.append("")
                        code_indent = " " * self._list_indent_spaces * paragraph_list_context_level
                        _append_block_separator(part, indent=code_indent)
                        continue
                    if code_block_acc is not None:
                        if not code_block_acc.in_code_block:
                            code_block_acc.start(list_level=paragraph_list_context_level)
                        code_block_acc.add_line(part)
                return

            if code_block_acc is not None:
                if not code_block_acc.in_code_block:
                    code_block_acc.start(list_level=paragraph_list_context_level)
                code_block_acc.add_line(
                    self._extract_paragraph_text_formatted(
                        para if para is not None else para_element,
                        preserve_formatting=False,
                        style_detector_config=style_detector_config,
                        literal_text=True,
                    )
                )

        def _append_code_images() -> None:
            references = self._render_inline_images(para_element)
            if not references and not layout.after:
                return
            if code_block_acc is not None and code_block_acc.in_code_block:
                code_markdown = code_block_acc.finalize()
                if code_markdown:
                    lines.extend((code_markdown, ""))
            layout.continuation = " " * self._list_indent_spaces * paragraph_list_context_level
            if references:
                _append_paragraph_line(layout.continuation + references)
            lines.append("")

        def _finish_code_at_section_break() -> None:
            if not has_section_break or not self._section_break_separator:
                return
            if code_block_acc is not None and code_block_acc.in_code_block:
                code_markdown = code_block_acc.finalize()
                if code_markdown:
                    lines.append(code_markdown)
                    lines.append("")
            _append_block_separator(self._section_break_separator)

        # 3a. Code block (style-based)
        if style_type == "code_block":
            _accumulate_code_paragraph()
            _append_code_images()
            _finish_code_at_section_break()
            return lines, stats

        # 3b. Shading-based code block (fallback)
        effective_style_config = style_detector_config or StyleDetectorConfig()
        if (
            owned_heading_level is None
            and para is not None
            and has_paragraph_gray_shading(
                para,
                wps_enabled=effective_style_config.wps_shading_enabled,
                word_enabled=effective_style_config.word_shading_enabled,
            )
        ):
            _accumulate_code_paragraph()
            _append_code_images()
            _finish_code_at_section_break()
            return lines, stats

        # 3c. A paragraph whose non-empty runs all carry one configured
        # character style is promoted to the corresponding block form.
        if para is not None and style_type is None and owned_heading_level is None:
            run_style_type, run_style_value = detect_full_paragraph_run_style(
                para,
                config=effective_style_config,
            )
            if run_style_type == "code_block":
                _accumulate_code_paragraph()
                _append_code_images()
                _finish_code_at_section_break()
                return lines, stats
            if run_style_type == "quote":
                style_type, style_value = run_style_type, run_style_value

        # 3d. Quote block
        if style_type == "quote":
            # Close any open code block first
            if code_block_acc is not None and code_block_acc.in_code_block:
                cb_md = code_block_acc.finalize()
                if cb_md:
                    lines.append(cb_md)
                    lines.append("")
            anchor_groups = self._semantic_v3_recovery.ordinary_anchor_groups(para_element)
            source_anchor = self._semantic_v3_recovery.source_anchor(para_element)
            inline_anchor_id: str | None = None
            if (
                source_anchor is not None
                and source_anchor.owner_kind == "ordinary_anchor"
                and (
                    source_anchor.block_kind == "paragraph"
                    or (source_anchor.block_kind == "list_item" and (not anchor_groups or anchor_groups[0].index == 0))
                )
            ):
                inline_anchor_id = source_anchor.source_id
            quote_parts = (
                self._render_page_break_parts(
                    para,
                    preserve_formatting=self._preserve_formatting,
                    style_detector_config=style_detector_config,
                    line_break_text="<br>" if inline_anchor_id is not None else "\n",
                    recover_semantic_references=True,
                )
                if para is not None
                and (inline_anchor_id is not None or has_page_break or semantic_reference_text is None)
                else [
                    ("text", semantic_reference_text.strip() if semantic_reference_text is not None else paragraph_text)
                ]
            )
            visible_quote = next((part for kind, part in quote_parts if kind == "text" and part.strip()), "")
            quote_ocr = layout.body(visible_quote)
            if quote_ocr:
                quote_parts = [("text", quote_ocr), *(part for part in quote_parts if part[0] == "separator")]
            if inline_anchor_id is not None:
                # Keep the paragraph/item ID on prose, before any trailing
                # page or section separator. Whole-container IDs are emitted
                # separately by the body walker after their final child.
                for part_index in range(len(quote_parts) - 1, -1, -1):
                    part_type, part = quote_parts[part_index]
                    if part_type == "text" and part.strip():
                        quote_parts[part_index] = ("text", f"{part} ^{inline_anchor_id}")
                        break
                else:
                    raise ValueError("an authenticated inline quote anchor has no visible paragraph content")
            level = style_value if isinstance(style_value, int) else 1
            prefix = ">" * max(level, 1)
            quote_indent = " " * self._list_indent_spaces * paragraph_list_context_level
            owner_kinds = tuple(
                group.anchor.block_kind
                for group in anchor_groups
                if group.anchor.block_kind not in {"paragraph", "image", "list_item"}
            )
            list_inside_quote = owner_kinds[:2] in {
                ("list", "block_quote"),
                ("list", "callout"),
            }
            quote_inside_list = owner_kinds[:2] in {
                ("block_quote", "list"),
                ("callout", "list"),
            }
            pending_marker = ""
            nested_level = 0
            has_quote_owner = any(kind in {"block_quote", "callout"} for kind in owner_kinds)
            # Without authenticated quote nesting, the content tree places
            # a styled quote inside the native list. Continuations share the
            # owner but have no marker of their own.
            if not has_quote_owner and layout.list_owner is not None and continuation_list_level is None:
                quote_inside_list = True
            if quote_inside_list or has_quote_owner:
                from docwen_core.docx_parsing.list_processing import (
                    detect_list_item,
                    format_list_marker,
                )

                nested_num_id, nested_ilvl, nested_list_type = detect_list_item(para, numbering_index)
                nested_level = nested_ilvl if isinstance(nested_ilvl, int) else 0
                number = para_element.find(f"{qn('w:pPr')}/{qn('w:numPr')}/{qn('w:numId')}")
                disabled_marker = number is not None and number.get(qn("w:val")) == "0"
                if has_quote_owner and not quote_inside_list:
                    list_inside_quote = list_inside_quote or nested_list_type is not None or disabled_marker
                    quote_indent = ""

                # A page break or multiline OCR can split the item, but
                # only the first rendered line advances the list.
                if nested_list_type == "ordered" and nested_num_id is not None and list_counter is not None:
                    pending_marker = _ordered_list_prefix(numbering_index, list_counter, nested_num_id, nested_level)
                elif nested_list_type:
                    pending_marker = format_list_marker("bullet", 0, self._unordered_list_marker_type) + " "

            layout.quote = (quote_indent, len(prefix))
            layout.continuation = f"{quote_indent}{prefix} "
            last_prose_index = max(
                (index for index, (kind, text) in enumerate(quote_parts) if kind == "text" and text.strip()),
                default=-1,
            )
            if pending_marker and last_prose_index < 0:
                quote_parts = [("text", ""), *(part for part in quote_parts if part[0] == "separator")]
            continuation_indent = " " * (continuation_list_marker_width or 2)
            for part_index, (part_type, part) in enumerate(quote_parts):
                if part_type == "separator":
                    _append_block_separator(
                        part,
                        indent=quote_indent,
                        destination=post_anchor_separators if part_index > last_prose_index else None,
                    )
                    continue
                if not part and not pending_marker:
                    continue
                for qline in part.splitlines() or [""]:
                    marker, pending_marker = pending_marker, ""
                    if list_inside_quote:
                        list_indent = " " * self._list_indent_spaces * nested_level
                        if marker:
                            layout.marker(marker)
                            continuation_indent = " " * layout.marker_width
                        layout.continuation = f"{prefix} {list_indent}{continuation_indent}"
                        list_prefix = f"{list_indent}{marker or continuation_indent}"
                        _append_paragraph_line(f"{prefix} {list_prefix}{qline}".rstrip())
                    elif quote_inside_list:
                        if marker:
                            list_indent = " " * self._list_indent_spaces * nested_level
                            layout.marker(marker, list_indent)
                            continuation_indent = layout.continuation
                            layout.continuation = f"{continuation_indent}{prefix} "
                            layout.quote = None
                            _append_paragraph_line(f"{list_indent}{marker}{prefix} {qline}".rstrip())
                        else:
                            _append_paragraph_line(f"{continuation_indent}{prefix} {qline}".rstrip())
                    else:
                        quote_line = f"{prefix} {qline}" if qline else prefix
                        _append_paragraph_line(f"{quote_indent}{quote_line}" if quote_indent else quote_line)
                lines.append("")
            if has_section_break and self._section_break_separator:
                _append_block_separator(self._section_break_separator, destination=post_anchor_separators)
            return lines, stats

        # ── 4. Close code block if exiting to normal content ────────
        if code_block_acc is not None and code_block_acc.in_code_block:
            cb_md = code_block_acc.finalize()
            if cb_md:
                lines.append(cb_md)
                lines.append("")

        # ── 5. Heading detection ────────────────────────────────────
        outline_lvl = self._get_outline_level(
            para_element,
            paragraph=para,
            diagnostic_sink=diagnostic_sink,
            diagnostic_location=diagnostic_location,
        )
        is_title_style = style_name in ("Title", "Subtitle")
        style_heading_level = self._heading_level_from_style(style_name)
        is_heading = (
            owned_heading_level is not None
            or outline_lvl is not None
            or style_heading_level is not None
            or is_title_style
        )

        # Determine heading level for Title/Subtitle styles
        heading_level = 1
        if owned_heading_level is not None:
            heading_level = owned_heading_level
        elif is_title_style and outline_lvl is None:
            heading_level = 1 if style_name == "Title" else 2
        elif is_heading and outline_lvl is not None:
            heading_level = max(1, min(9, outline_lvl))
        elif style_heading_level is not None:
            heading_level = style_heading_level

        # ── 6. Extract text ─────────────────────────────────────────
        text = paragraph_text
        source_anchor = self._semantic_v3_recovery.source_anchor(para_element)
        if (
            source_anchor is not None
            and source_anchor.owner_kind == "semantic_target"
            and not self._extensions.captions_references
        ):
            source_anchor = None

        # ── 6a. Formula extraction (H2) — OMML → LaTeX ──────────────
        _MATH_NS = OMML_NS["m"]
        _formula_text: str | None = None
        _has_formula = (
            para_element.find(f".//{{{_MATH_NS}}}oMath") is not None
            or para_element.find(f".//{{{_MATH_NS}}}oMathPara") is not None
        )
        if _has_formula:
            _formula_text = self._build_paragraph_text_with_formulas(
                para_element,
                para,
                preserve_formatting=(self._preserve_heading_formatting if is_heading else self._preserve_formatting),
                style_detector_config=style_detector_config,
            )

        ocr_only = layout.body(text) if not is_heading and _formula_text is None else ""
        # A native list marker is visible even if its paragraph is empty
        # or its sole image yielded neither a retained link nor OCR text.
        num_id, ilvl, list_type = None, None, None
        if not is_heading and para is not None and numbering_index is not None:
            from docwen_core.docx_parsing.list_processing import detect_list_item

            num_id, ilvl, list_type = detect_list_item(para, numbering_index)
            if layout.list_owner is not None and list_type:
                num_id = layout.list_owner.numbering_id
                ilvl = layout.list_owner.level
                list_type = "ordered" if layout.list_owner.ordered else "bullet"

        if not text and _formula_text is None and not ocr_only and not list_type:
            # Empty paragraph — emit page/section break separators if any
            if has_page_break and self._page_break_separator:
                _append_block_separator(self._page_break_separator)
            if has_section_break and self._section_break_separator:
                _append_block_separator(self._section_break_separator)
            if not is_heading and not lines:
                return [""], stats
            return lines, stats

        # ── 7. Heading output ───────────────────────────────────────
        if is_heading:
            if heading_level > 6 and not self._extensions.extended_headings:
                self._record_extension_loss("extended_headings", "Heading levels 7–9 were exported at level 6.")
            prefix = "#" * (heading_level if self._extensions.extended_headings else min(heading_level, 6))
            quote_prefix = _nested_ordinary_anchor_marker_prefix(
                tuple(
                    group
                    for group in self._semantic_v3_recovery.ordinary_anchor_groups(para_element)
                    if group.anchor.block_kind in {"block_quote", "callout", "list", "list_item"}
                )
            )
            if ">" in quote_prefix:
                prefix = f"{quote_prefix}{prefix}"
                layout.continuation = quote_prefix
                layout.quote = ("", layout.quote_level)
            if _formula_text is not None:
                display_text = _formula_text
            elif self._preserve_heading_formatting and para is not None:
                display_text = self._extract_paragraph_text_formatted(
                    para,
                    preserve_formatting=True,
                    style_detector_config=style_detector_config,
                )
            else:
                display_text = self._extract_paragraph_text_formatted(
                    para if para is not None else para_element,
                    preserve_formatting=False,
                    style_detector_config=style_detector_config,
                    reference_spans=self._paragraph_reference_spans(para_element),
                )

            heading_parts: list[tuple[str, str]] | None = None
            heading_text_index: int | None = None
            if has_page_break and para is not None:
                heading_parts = self._render_page_break_parts(
                    para,
                    preserve_formatting=self._preserve_heading_formatting,
                    style_detector_config=style_detector_config,
                    recover_semantic_references=True,
                )
                heading_text_index = next(
                    (index for index, (part_type, _part) in enumerate(heading_parts) if part_type == "text"),
                    None,
                )
                if heading_text_index is not None:
                    display_text = heading_parts[heading_text_index][1]

            resolved_v4_heading = (
                self._resolved_v4_recovery.heading_import(para)
                if self._resolved_v4_recovery is not None and para is not None
                else None
            )
            if resolved_v4_heading is not None:
                for diagnostic in resolved_v4_heading.diagnostics:
                    self._resolved_v4_diagnostics.append((diagnostic.code, diagnostic.message, diagnostic_location))
                    if diagnostic_sink is not None:
                        diagnostic_sink.report_diagnostic(
                            "warning",
                            diagnostic.message,
                            code=diagnostic.code,
                            location=diagnostic_location,
                        )
            else:
                # Historical pStyle/add/remove behavior is isolated from an
                # authenticated resolved-v4 package.  A v4 Word list number is
                # a separate proven fact and is never inserted into or parsed
                # from the authored Heading text.
                if numbering_index is not None and list_counter is not None and para is not None:
                    from docwen_core.docx_parsing.list_processing import detect_list_item, format_list_marker

                    native_num_id, native_ilvl, _native_type = detect_list_item(para, numbering_index)
                    level_info = (
                        numbering_index.lookup(native_num_id, native_ilvl)
                        if native_num_id is not None and native_ilvl is not None
                        else None
                    )
                    if level_info is not None:
                        counter_val = list_counter.next(level_info.num_id, level_info.ilvl, start=level_info.start)
                        is_ordinary_container = (
                            level_info.num_id,
                            str(level_info.ilvl),
                        ) in self._ordinary_container_list_bindings and level_info.num_fmt in {"decimal", "bullet"}
                        if is_ordinary_container:
                            # A native container marker owns the Heading block,
                            # not its authored text. Count once even when the
                            # Heading's own numbering is being removed.
                            marker = format_list_marker(
                                "bullet" if level_info.num_fmt == "bullet" else "ordered",
                                counter_val,
                                self._unordered_list_marker_type,
                            )
                            indent = " " * self._list_indent_spaces * level_info.ilvl
                            marker_prefix = f"{indent}{marker} "
                            if ">" in quote_prefix:
                                owners = tuple(
                                    group
                                    for group in reversed(
                                        self._semantic_v3_recovery.ordinary_anchor_groups(para_element)
                                    )
                                    if group.anchor.block_kind in {"block_quote", "callout", "list", "list_item"}
                                )
                                list_positions = [
                                    index
                                    for index, group in enumerate(owners)
                                    if group.anchor.block_kind in {"list", "list_item"}
                                ]
                                marker_owner = list_positions[-1] if list_positions else None
                                container_prefix = "".join(
                                    "> "
                                    if group.anchor.block_kind in {"block_quote", "callout"}
                                    else f"{marker} "
                                    if index == marker_owner
                                    else "  "
                                    for index, group in enumerate(owners)
                                )
                                if marker_owner is None:
                                    container_prefix += marker_prefix
                                prefix = container_prefix + "#" * (
                                    heading_level if self._extensions.extended_headings else min(heading_level, 6)
                                )
                            else:
                                prefix = f"{marker_prefix}{prefix}"
                        else:
                            num_prefix = numbering_index.render_numbering_text(
                                level_info,
                                counter_val,
                                parent_counters=list_counter.snapshot(level_info.num_id),
                            )
                            if num_prefix and not remove_numbering:
                                display_text = f"{num_prefix}{display_text}"

                if remove_numbering:
                    from docwen_core.text.heading_numbering import strip_heading_prefix

                    numbering, _plain_without_numbering = strip_heading_prefix(
                        text,
                        rules=heading_cleanup_rules,
                    )
                    if numbering:
                        start = visible_paragraph_text.find(numbering)
                        if start < 0:
                            raise ValueError("heading cleanup prefix is outside the visible source text")
                        end = start + len(numbering)
                        while end < len(visible_paragraph_text) and visible_paragraph_text[end] in " \t\u00a0\u3000":
                            end += 1
                        cursor = 0

                        def _remove_source_prefix(fragment: str) -> str:
                            nonlocal cursor
                            offset = cursor
                            cursor += len(fragment)
                            lo = max(0, start - offset)
                            hi = min(len(fragment), end - offset)
                            return fragment[:lo] + fragment[hi:] if lo < hi else fragment

                        if heading_parts is not None and para is not None:
                            heading_parts = self._render_page_break_parts(
                                para,
                                preserve_formatting=self._preserve_heading_formatting,
                                style_detector_config=style_detector_config,
                                recover_semantic_references=True,
                                text_transform=_remove_source_prefix,
                            )
                            heading_text_index = next(
                                (index for index, (kind, _part) in enumerate(heading_parts) if kind == "text"),
                                None,
                            )
                            display_text = (
                                heading_parts[heading_text_index][1] if heading_text_index is not None else ""
                            )
                        else:
                            display_text = self._build_paragraph_text_with_formulas(
                                para_element,
                                para,
                                preserve_formatting=self._preserve_heading_formatting,
                                style_detector_config=style_detector_config,
                                text_transform=_remove_source_prefix,
                            )

                # Add new numbering after potential removal on the isolated
                # historical route only.
                if heading_formatter is not None:
                    protected_marker = has_incomplete_numbering_marker(text) or (
                        not remove_numbering and marked_heading_prefix(text) is not None
                    )
                    if protected_marker:
                        # Inspect authored text rather than Markdown styling
                        # around its runs, while still advancing the counter.
                        heading_formatter.format_heading(text, heading_level)
                    else:
                        display_text = heading_formatter.format_heading(display_text, heading_level)

            structural_owner = (
                source_anchor is not None
                and source_anchor.owner_kind == "ordinary_anchor"
                and source_anchor.block_kind in {"block_quote", "callout", "list"}
            )
            # Whole-block IDs are emitted after their final native child by
            # the body walker; they do not become a Heading's own target ID.
            if source_anchor is not None and not structural_owner:
                if source_anchor.owner_kind != "semantic_target" or source_anchor.block_kind != "heading":
                    raise ValueError("a v3 Heading paragraph has non-Heading source ownership")
                display_text = f"{display_text} ^{source_anchor.source_id}"

            if heading_parts is not None:
                if heading_text_index is not None:
                    heading_parts[heading_text_index] = ("text", display_text)
                for part_type, part in heading_parts:
                    if part_type == "separator":
                        _append_block_separator(part)
                    elif part:
                        inline_part = part.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")
                        _append_paragraph_line(f"{prefix} {inline_part}")
                        lines.append("")
            else:
                inline_title = display_text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")
                _append_paragraph_line(f"{prefix} {inline_title}")
                lines.append("")
            if has_section_break and self._section_break_separator:
                _append_block_separator(self._section_break_separator)
            stats["headings"] += 1
        else:
            # ── 8. Regular paragraph ────────────────────────────────
            from docwen_core.docx_parsing.list_processing import format_list_marker

            if ocr_only:
                display = ocr_only
            elif _formula_text is not None:
                display = _formula_text
            elif semantic_reference_text is not None:
                display = self._extract_paragraph_text_formatted(
                    para if para is not None else para_element,
                    preserve_formatting=self._preserve_formatting,
                    style_detector_config=style_detector_config,
                    reference_spans=self._paragraph_reference_spans(para_element),
                )
            else:
                formatted_text = self._extract_paragraph_text_formatted(
                    para if para is not None else para_element,
                    preserve_formatting=self._preserve_formatting,
                    style_detector_config=style_detector_config,
                )
                display = formatted_text
            # A native Word list owns its visible checkbox state. Plain prose
            # with the same characters remains literal; only the list prefix
            # is emitted as generated task syntax before its item marker.
            task = re.match(r"^\[([ xX])\](?=\s)", paragraph_text) if list_type else None
            if task is not None:
                encoded_prefix = f"\\[{task[1]}\\]"
                if display.startswith(encoded_prefix):
                    display = task[0] + display[len(encoded_prefix) :]
            if source_anchor is not None:
                if source_anchor.owner_kind == "semantic_target" and source_anchor.block_kind in {
                    "figure",
                    "equation",
                    "code_block",
                }:
                    pass
                elif source_anchor.owner_kind != "ordinary_anchor":
                    raise ValueError("a v3 ordinary paragraph has invalid source ownership")
                elif source_anchor.block_kind == "paragraph":
                    display = f"{display} ^{source_anchor.source_id}"
                elif source_anchor.block_kind == "list_item":
                    anchor_group = self._semantic_v3_recovery.ordinary_anchor_group(para_element)
                    if anchor_group is None or anchor_group.index == 0:
                        display = f"{display} ^{source_anchor.source_id}"

            page_parts = (
                self._render_page_break_parts(
                    para,
                    preserve_formatting=self._preserve_formatting,
                    style_detector_config=style_detector_config,
                    recover_semantic_references=True,
                )
                if has_page_break and para is not None
                else None
            )
            if ocr_only and page_parts is not None:
                page_parts = [("text", display), *(part for part in page_parts if part[0] == "separator")]
            elif list_type and page_parts and all(kind == "separator" for kind, _ in page_parts):
                page_parts.insert(0, ("text", display))

            def _append_display(part: str, prefix: str = "") -> None:
                if ocr_only:
                    first, *remaining = part.splitlines()
                    _append_paragraph_line(
                        "\n".join([prefix + first, *(layout.continuation + line if line else "" for line in remaining)])
                    )
                else:
                    _append_paragraph_line(prefix + part if part else prefix.rstrip())

            # Keep the established pStyle layout/removal policy while using
            # the concrete binding and the same counter as direct numPr.
            style_numbering = (
                para is not None
                and para._p.find(
                    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr/"
                    "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}numPr"
                )
                is None
            )
            if list_type and num_id and style_numbering and numbering_index is not None:
                level_info = numbering_index.lookup(num_id, ilvl if isinstance(ilvl, int) else 0)
                if level_info is not None and not remove_numbering:
                    num_id_key = num_id
                    counter_val = (
                        list_counter.next(num_id_key, level_info.ilvl, start=level_info.start)
                        if list_counter
                        else level_info.start
                    )
                    parent_counters = list_counter.snapshot(num_id_key) if list_counter else None
                    pstyle_prefix = (
                        format_list_marker("bullet", 0, self._unordered_list_marker_type) + " "
                        if level_info.num_fmt == "bullet"
                        else numbering_index.render_numbering_text(
                            level_info, counter_val, parent_counters=parent_counters
                        )
                    )
                    first_prefix = pstyle_prefix
                else:
                    first_prefix = ""
                layout.marker(first_prefix)
                if page_parts is not None:
                    first_text = True
                    continuation_indent = (
                        " " * len(first_prefix)
                        if first_prefix and _COMMONMARK_LIST_PREFIX_RE.fullmatch(first_prefix)
                        else ""
                    )
                    for part_type, part in page_parts:
                        if part_type == "separator":
                            _append_block_separator(part, indent=continuation_indent if not first_text else "")
                        elif first_text:
                            _append_display(part, first_prefix)
                            first_text = False
                        else:
                            lines.append(f"{continuation_indent}{part}")
                else:
                    _append_display(display, first_prefix)
            elif list_type and num_id and list_counter is not None:
                # Standard list item — indent and prefix with marker
                level = ilvl if isinstance(ilvl, int) else 0
                indent = " " * self._list_indent_spaces * level
                if list_type == "ordered":
                    first_prefix = _ordered_list_prefix(numbering_index, list_counter, num_id, level)
                else:
                    first_prefix = format_list_marker("bullet", 0, self._unordered_list_marker_type) + " "
                layout.marker(first_prefix, indent)
                if page_parts is not None:
                    first_text = True
                    content_indent = " " * max(self._list_indent_spaces, len(first_prefix))
                    continuation_indent = f"{indent}{content_indent}"
                    for part_type, part in page_parts:
                        if part_type == "separator":
                            _append_block_separator(part, indent=continuation_indent if not first_text else indent)
                        elif first_text:
                            _append_display(part, indent + first_prefix)
                            first_text = False
                        else:
                            lines.append(f"{continuation_indent}{part}")
                else:
                    _append_display(display, indent + first_prefix)
            elif continuation_list_level is not None:
                marker_width = continuation_list_marker_width or self._list_indent_spaces
                indent = " " * (self._list_indent_spaces * continuation_list_level + marker_width)
                layout.continuation = indent
                if page_parts is not None:
                    for part_type, part in page_parts:
                        if part_type == "separator":
                            _append_block_separator(part, indent=indent)
                        else:
                            _append_display(part, indent)
                else:
                    _append_display(display, indent)
            else:
                # A normal paragraph interrupts layout, not an OOXML numbering
                # instance. The same numId continues after intervening prose;
                # a separate instance/startOverride owns an explicit restart.
                # Page break text splitting
                if page_parts is not None:
                    for part_type, part in page_parts:
                        if part_type == "separator":
                            _append_block_separator(part)
                        else:
                            _append_paragraph_line(part)
                else:
                    _append_paragraph_line(display)

            if has_section_break and self._section_break_separator:
                _append_block_separator(self._section_break_separator)
            if not lines or lines[-1] != "":
                lines.append("")
            stats["paragraphs"] += 1

        return lines, stats

    def _render_page_break_parts(
        self,
        para: Any,
        *,
        preserve_formatting: bool | None = None,
        preserve_whitespace: bool = False,
        literal_text: bool = False,
        style_detector_config: Any = None,
        line_break_text: str = "\n",
        recover_semantic_references: bool = False,
        text_transform: Callable[[str], str] | None = None,
    ) -> list[tuple[str, str]]:
        """Render page-separated paragraph parts without losing rich content."""
        from docwen_plugin_document.shared.markdown_runs import (
            render_paragraph_runs_split_on_page_breaks,
        )

        segments = render_paragraph_runs_split_on_page_breaks(
            para,
            note_extractor=self._note_extractor,
            preserve_formatting=(self._preserve_formatting if preserve_formatting is None else preserve_formatting),
            syntax_config=self._syntax_for_rendering(),
            navigation=self._heading_navigation,
            style_detector_config=style_detector_config,
            math_renderer=self._render_formula,
            image_renderer=self._render_inline_images,
            line_break_text=line_break_text,
            text_transform=text_transform,
            reference_spans=(self._paragraph_reference_spans(para._p) if recover_semantic_references else None),
            literal_text=literal_text,
        )
        parts: list[tuple[str, str]] = []
        for index, segment in enumerate(segments):
            text = segment if preserve_whitespace else segment.strip()
            if text:
                parts.append(("text", text))
            if index < len(segments) - 1 and self._page_break_separator and (not parts or parts[-1][0] != "separator"):
                parts.append(("separator", self._page_break_separator))

        if not parts:
            return [("text", "")]
        return parts

    def _paragraph_list_item_level(self, para: Any, numbering_index: Any = None) -> int | None:
        """Return the Word list item level for the paragraph itself."""
        if para is None:
            return None
        from docwen_core.docx_parsing.list_processing import detect_list_item

        _num_id, ilvl, list_type = detect_list_item(para, numbering_index)
        if list_type and isinstance(ilvl, int):
            return ilvl
        return None

    def _paragraph_list_context_level(self, para: Any, numbering_index: Any = None) -> int:
        """Return Markdown block indentation level for a list-contained paragraph."""
        item_level = self._paragraph_list_item_level(para, numbering_index)
        return item_level + 1 if item_level is not None else 0

    def _is_list_continuation_paragraph(self, para: Any) -> bool:
        """Return True when a paragraph should stay inside the previous list item."""
        if para is None:
            return False
        style_name = ""
        if getattr(para, "style", None) is not None:
            style_name = getattr(para.style, "name", "") or ""
        return style_name in _LIST_CONTEXT_STYLE_NAMES or self._has_extra_list_indent(para)

    def _has_extra_list_indent(self, para: Any) -> bool:
        current_left = self._indent_twips(getattr(getattr(para, "paragraph_format", None), "left_indent", None))
        if current_left is None:
            return False
        style = getattr(para, "style", None)
        style_left = self._indent_twips(getattr(getattr(style, "paragraph_format", None), "left_indent", None)) or 0
        return current_left - style_left >= _MIN_EXTRA_LIST_INDENT_TWIPS

    def _table_has_extra_list_indent(self, tbl_element: Any) -> bool:
        try:
            from docx.oxml.ns import qn

            tbl_pr = tbl_element.find(qn("w:tblPr"))
            if tbl_pr is None:
                return False
            tbl_ind = tbl_pr.find(qn("w:tblInd"))
            if tbl_ind is None:
                return False
            indent_value = tbl_ind.get(qn("w:w")) or tbl_ind.get("w:w")
            if indent_value is None:
                return False
            return int(indent_value) >= _MIN_EXTRA_LIST_INDENT_TWIPS
        except Exception:
            return False

    @staticmethod
    def _indent_twips(indent: Any) -> int | None:
        if indent is None:
            return None
        twips = getattr(indent, "twips", None)
        if twips is not None:
            return int(twips)
        try:
            return int(indent)
        except (TypeError, ValueError):
            return None

    def _render_formula(self, element: Any, source_part: str = "word/document.xml") -> str:
        """Use explicit Office math identity and report this XML occurrence."""

        def report_failure(loss: ConversionLoss) -> None:
            location = source_part + ":" + element.getroottree().getpath(element)
            diagnostic = replace(loss, source_location=location, output_location="")
            if diagnostic not in self._formula_diagnostics:
                self._formula_diagnostics.append(diagnostic)

        return extract_formula_from_element(element, messages=self._loss_messages, on_failure=report_failure)

    def _build_paragraph_text_with_formulas(
        self,
        para_element: Any,
        para: Any,
        *,
        preserve_formatting: bool = True,
        style_detector_config: Any = None,
        text_transform: Callable[[str], str] | None = None,
        image_renderer: Callable[[Any], str] | None = None,
    ) -> str:
        """Render formulas and surrounding text through the shared run walker."""
        from docwen_plugin_document.shared.markdown_runs import render_paragraph_runs

        return render_paragraph_runs(
            para if para is not None else para_element,
            note_extractor=self._note_extractor,
            preserve_formatting=preserve_formatting,
            syntax_config=self._syntax_for_rendering(),
            navigation=self._heading_navigation,
            style_detector_config=style_detector_config,
            math_renderer=self._render_formula,
            text_transform=text_transform,
            image_renderer=image_renderer or self._render_inline_images,
            reference_spans=self._paragraph_reference_spans(para_element),
        )

    def _extract_paragraph_text_raw(self, para_element: Any) -> str:
        """Extract text from raw XML paragraph element (fallback)."""
        from docx.oxml.ns import qn

        parts: list[str] = []
        for run in para_element.findall(qn("w:r")):
            t = run.find(qn("w:t"))
            if t is not None and t.text:
                parts.append(t.text)
        return "".join(parts)

    def _paragraph_reference_spans(self, paragraph_element: Any) -> dict[Any, tuple[Any, str]]:
        spans = self._semantic_v3_recovery.paragraph_reference_spans(
            paragraph_element, emit_references=self._extensions.captions_references
        )
        if not spans and self._extensions.captions_references and self._semantic_bookmark_inventory is not None:
            render_semantic_reference_text(
                paragraph_element,
                bookmark_inventory=self._semantic_bookmark_inventory,
                reference_spans=spans,
            )
        return spans

    def _extract_paragraph_text_formatted(
        self,
        para_element: Any,
        *,
        preserve_formatting: bool = True,
        style_detector_config: Any = None,
        reference_spans: dict[Any, tuple[Any, str]] | None = None,
        literal_text: bool = False,
        escape_literal_text: bool = True,
        text_transform: Callable[[str], str] | None = None,
        image_renderer: Callable[[Any], str] | None = None,
    ) -> str:
        """Extract text with inline formatting markers.

        Delegates to shared ``render_paragraph_runs`` for formatting
        and hyperlink target resolution.
        """
        from docwen_plugin_document.shared.markdown_runs import render_paragraph_runs

        return render_paragraph_runs(
            para_element,
            note_extractor=self._note_extractor,
            preserve_formatting=preserve_formatting,
            syntax_config=self._syntax_for_rendering(),
            navigation=self._heading_navigation,
            style_detector_config=style_detector_config,
            reference_spans=reference_spans,
            literal_text=literal_text,
            escape_literal_text=escape_literal_text,
            text_transform=text_transform,
            image_renderer=image_renderer or self._render_inline_images,
        )

    @staticmethod
    def _inline_image_reference(reference: str) -> str:
        text = reference.rstrip("\n")
        # OCR blockquotes and multiline sidecar projections need a block
        # boundary before following prose, while a plain image stays inline.
        return f"{text}\n\n" if "\n" in text else text

    def _render_inline_images(self, element: Any) -> str:
        """Render only successfully extracted occurrences at their XML positions."""
        return "".join(self._inline_image_refs.get(node, "") for node in visible_pictures(element))

    def _image_names_for_output(self, output_dir: str) -> ImageExtractionNames:
        if self._image_names is None or str(self._image_names.directory) != output_dir:
            self._image_names = ImageExtractionNames(output_dir)
        return self._image_names

    def _process_images_for_output(
        self,
        element: Any,
        part: Any,
        context: Any,
        *,
        prefer_source_names: bool = False,
        preserve_resources: bool = True,
        preserve_owner: bool = False,
    ) -> tuple[list[str], list[ImageInfo]]:
        """Extract images from *element* and produce Markdown refs.

        Uses the shared ``extract_images_from_element`` helper and the
        core ``generate_image_markdown`` function so that output respects
        request-owned image mode and link-style policy.

        Returns (refs, infos) so the caller can attach OCR text.
        """
        from docwen_core.docx_parsing.image_extraction import (
            extract_images_from_element,
        )
        from docwen_core.text.image_markdown import generate_image_markdown

        output_dir = str(context.workspace.staging_dir)
        infos = extract_images_from_element(
            element,
            part.related_parts,
            output_dir,
            name_prefix="docx-image",
            prefer_source_names=prefer_source_names,
            name_allocator=self._image_names_for_output(output_dir),
        )
        export_modes = self._request_policy.resolve_export_modes()
        image_mode = export_modes["image_extraction_mode"]
        if image_mode not in {"file", "base64", "embed", "omit"}:
            image_mode = "file"

        def image_link_style(info: ImageInfo) -> str:
            # Markdown link labels accept standard image syntax without a second set of link brackets.
            if prefer_source_names or _image_is_inside_hyperlink(info):
                return "markdown_embed"
            return self._request_policy.image_link_style

        if preserve_resources:
            refs = [
                ""
                if image_mode == "omit" and _image_is_inside_hyperlink(info)
                else generate_image_markdown(
                    image_path=self._image_markdown_path(info, image_mode),
                    image_mode=image_mode,
                    image_link_style=image_link_style(info),
                    alt_text=info.alt,
                    export_semantics=self._request_policy.export,
                )
                + "\n"
                for info in infos
            ]
        elif preserve_owner:
            refs = [RESOURCELESS_IMAGE_CARRIER + "\n" for _info in infos]
        else:
            refs = ["" for _info in infos]
        if preserve_resources:
            for info in infos:
                self._register_image_artifact(context, info)
        return refs, infos

    @staticmethod
    def _discard_unpreserved_images(infos: list[Any]) -> None:
        """Remove request-owned extraction bytes after OCR-only use."""
        from pathlib import Path

        for info in infos:
            Path(info.path).unlink(missing_ok=True)

    @staticmethod
    def _image_markdown_path(info: Any, image_mode: str) -> str:
        """Return the path/target that should appear in Markdown."""
        from pathlib import Path

        if image_mode == "base64":
            return info.path
        return Path(info.path).name

    def _register_image_artifact(self, context: Any, info: Any) -> None:
        """Stage an image manifest until the primary Markdown is durable."""
        from pathlib import Path

        from docwen_core.models.artifact import ARTIFACT_KIND_IMAGE, ArtifactManifest

        registered_paths = {
            str(Path(artifact.staging_path).resolve())
            for artifact in [
                *getattr(context.workspace, "registered_artifacts", []),
                *self._pending_artifacts,
            ]
        }
        image_path = str(Path(info.path).resolve())
        if image_path in registered_paths:
            return

        suggested_name = Path(info.path).name
        self._pending_artifacts.append(
            ArtifactManifest(
                artifact_id=str(uuid.uuid4()),
                kind=ARTIFACT_KIND_IMAGE,
                staging_path=info.path,
                suggested_name=suggested_name,
                media_type=info.content_type or "application/octet-stream",
                metadata={
                    "source_format": "docx",
                    "rel_id": info.rel_id,
                    "alt": info.alt,
                },
                is_primary=False,
            )
        )

    def _discard_pending_artifacts(self) -> None:
        """Delete uncommitted sidecars and clear their request-local manifests."""

        from pathlib import Path

        for artifact in self._pending_artifacts:
            Path(artifact.staging_path).unlink(missing_ok=True)
        self._pending_artifacts.clear()
        if self._pending_primary_path is not None:
            Path(self._pending_primary_path).unlink(missing_ok=True)
            self._pending_primary_path = None

    def _ocr_per_image(
        self,
        image_markdown: str,
        info: ImageInfo,
        main_stem: str,
        img_seq: int,
        ocr_placement: str,
        context: Any,
        *,
        ocr_language: str = "auto",
        current_locale: str = "zh_CN",
    ) -> tuple[SemanticOCR, str]:
        """Keep the recognition with its occurrence, independently of sidecar output."""
        from docwen_core.detection import detect_content_format
        from docwen_core.text.ocr import run_ocr_outcome
        from docwen_core.text.table_recognition import (
            enrich_ocr_table_structure,
            request_table_options,
        )

        md_style = self._request_policy.export.md_file_link_style
        tables_enabled, strategy, check = request_table_options(context)
        if check:
            check()
        source_format = detect_content_format(str(info.path)).format
        key = self._image_ocr.key(info.path, source_format, ocr_language, current_locale, tables_enabled)
        cached = self._image_ocr.results.get(key)
        if cached is None:
            outcome = run_ocr_outcome(
                info.path,
                source_format=source_format,
                ocr_language=ocr_language,
                current_locale=current_locale,
            )
            outcome, table_outcome = enrich_ocr_table_structure(info.path, outcome, context=context)
            self._image_ocr.results[key] = outcome, table_outcome
        else:
            outcome, table_outcome = cached
            if table_outcome.recognized_table and table_outcome.merge_strategy != strategy:
                table_outcome = replace(table_outcome, merge_strategy=strategy)
                outcome = replace(outcome, table_structure=table_outcome)
        if check:
            check()
        if table_outcome.fallback_required:
            locations = [f"image {img_seq}, crop {crop}" for crop in table_outcome.failed_crops]
            for location in locations or [f"image {img_seq}"]:
                context.progress.report_diagnostic(
                    "warning",
                    "Table structure recognition failed. Plain OCR text was retained.",
                    code=table_outcome.diagnostic_code,
                    location=location,
                )
        _report_ocr_best_effort(
            context.progress,
            outcome.status,
            location=str(info.path),
        )
        ocr_text = outcome.recognized_text
        recognition = semantic_ocr(outcome, table_outcome)
        ocr_markdown = outcome.structured_markdown if ocr_placement == "image_md" else ""
        if recognition.status != "recognized":
            return recognition, ""

        if ocr_placement == "image_md":
            sidecar_stem = f"{main_stem}__img_{img_seq:03d}_ocr"
            sidecar_text, repl_link = build_image_ocr_sidecar(
                sidecar_stem=sidecar_stem,
                source_format="docx",
                image_markdown=image_markdown,
                ocr_text=ocr_text,
                md_link_style=md_style,
                ocr_markdown=ocr_markdown or None,
                ocr_blockquote_title=self._request_policy.ocr_blockquote_title,
                yaml_key_labels=getattr(getattr(context, "request", None), "options", {}).get(
                    "yaml_key_labels", getattr(context, "yaml_key_labels", None)
                ),
            )
            # Write sidecar to staging
            from pathlib import Path

            sidecar_path = context.workspace.create_artifact_path("auxiliary", ".md")
            sidecar_file = Path(sidecar_path)
            try:
                sidecar_file.write_text(sidecar_text, encoding="utf-8")
            except BaseException:
                sidecar_file.unlink(missing_ok=True)
                raise
            # Register artifact
            import uuid

            from docwen_core.markdown_utils import sanitize_filename
            from docwen_core.models.artifact import ArtifactManifest

            ocr_md_name = sanitize_filename(f"{sidecar_stem}.md")
            sidecar_artifact = ArtifactManifest(
                artifact_id=str(uuid.uuid4()),
                kind="auxiliary",
                staging_path=sidecar_path,
                suggested_name=ocr_md_name,
                media_type="text/markdown",
                metadata={"source_format": "docx", "ocr": True},
                is_primary=False,
            )
            self._pending_artifacts.append(sidecar_artifact)
            return recognition, repl_link
        return recognition, ""

    def _get_outline_level(
        self,
        para_element: Any,
        *,
        paragraph: Any = None,
        diagnostic_sink: Any = None,
        diagnostic_location: str = "",
    ) -> int | None:
        """Get the effective heading level, including inherited style values.

        Word stores the outline level for built-in Heading styles in
        ``styles.xml`` rather than directly on most paragraphs.  Check direct
        paragraph formatting first, then walk the paragraph style's
        ``basedOn`` chain.  Word's ``outlineLvl=9`` sentinel means body text
        and is deliberately excluded.
        """
        try:
            from docx.oxml.ns import qn

            body_text_outline = -1

            def _level_from_properties(properties: Any) -> int | None:
                if properties is None:
                    return None
                outline = properties.find(qn("w:outlineLvl"))
                if outline is not None:
                    val = outline.get(qn("w:val"))
                    if val is not None:
                        level = int(val)
                        if 0 <= level <= 8:
                            return level + 1  # 0-based → 1-based
                        if level == 9:
                            return body_text_outline

                return None

            direct_level = _level_from_properties(para_element.find(qn("w:pPr")))
            if direct_level == body_text_outline:
                return None
            if direct_level is not None:
                return direct_level

            style = getattr(paragraph, "style", None)
            visited: set[str] = set()
            while style is not None:
                style_id = str(getattr(style, "style_id", ""))
                if style_id in visited:
                    break
                visited.add(style_id)
                style_element = getattr(style, "element", None)
                # Some callers supply lightweight style doubles carrying only
                # a name/id.  Do not interpret their dynamic attributes as
                # real WordprocessingML properties.
                if not isinstance(getattr(style_element, "tag", None), str):
                    break
                style_level = _level_from_properties(getattr(style_element, "pPr", None))
                if style_level == body_text_outline:
                    return None
                if style_level is not None:
                    return style_level
                style = getattr(style, "base_style", None)
        except Exception as exc:
            if diagnostic_sink is not None:
                diagnostic_sink.report_diagnostic(
                    "warning",
                    (
                        "Could not parse a Word outline level; kept the paragraph "
                        f"and used style fallback after {type(exc).__name__}."
                    ),
                    code="DOCX2MD-OUTLINE-FALLBACK",
                    location=diagnostic_location,
                )
        return None

    @staticmethod
    def _heading_level_from_style(style_name: str) -> int | None:
        """Extract an exact 1-9 level from ``Heading N``/``HeadingN``."""
        match = re.fullmatch(r"heading\s*([1-9])", style_name.strip(), flags=re.IGNORECASE)
        return int(match.group(1)) if match is not None else None

    # ── Table processing ────────────────────────────────────────────

    def _get_cell_text(
        self,
        cell: Any,
        para_by_element: dict[int, Any] | None,
        list_counter: ListCounterManager,
        _depth: int = 0,
        table_merge_strategy: str = "fill",
        preserve_formatting: bool = True,
        content: DocxContent | None = None,
        anchor: SemanticTableCell | None = None,
        image_renderer: Callable[[Any], str] | None = None,
    ) -> str:
        """Extract formatted text from a table cell (``<w:tc>``).

        Delegates to ``render_paragraph_runs`` for formatting, handles
        formula content (OMML → LaTeX) and nested tables (``<w:tbl>``).

        Args:
            cell: The ``<w:tc>`` lxml element.
            para_by_element: Lookup from element id to python-docx Paragraph.
            _depth: Recursion depth for nested tables.
        """
        from docwen_core.docx_parsing.list_processing import format_list_marker
        from docwen_plugin_document.shared.markdown_runs import render_paragraph_runs

        cell_text_parts: list[str] = []

        # Preserve direct child order so an image remains associated with the
        # exact paragraph/cell that owned it instead of drifting to the last
        # Markdown row of the whole table.
        if (
            content
            and anchor
            and any(isinstance(block, (SemanticList, SemanticQuote, SemanticTable)) for block in anchor.blocks)
        ):
            tree = cell.getroottree()
            location = f"{content.flow.parts[tree.getroot()]}:{tree.getpath(cell)}"
            self._projection_diagnostics.append(
                (
                    "DOCX-CELL-BLOCK-LAYOUT",
                    "Cell lists, quotations or nested tables were rendered as lines in a Markdown table cell.",
                    location,
                )
            )

        def marker_for(owner: SemanticList) -> str:
            if owner.ordered:
                assert owner.numbering_id is not None and content is not None
                return _ordered_list_prefix(content.numbering, list_counter, owner.numbering_id, owner.level)
            return format_list_marker("bullet", 0, self._unordered_list_marker_type) + " "

        ordered = (
            ((content.native(block), block, prefix) for block, prefix in cell_leaves(anchor.blocks, marker_for))
            if content and anchor
            else ((element, None, "") for element in block_children(cell))
        )
        for child, child_block, prefix in ordered:
            tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if tag == "tbl" and _depth < 16:
                nested_lines, _ = self._process_table(
                    child,
                    para_by_element=para_by_element,
                    list_counter=list_counter,
                    _depth=_depth + 1,
                    table_merge_strategy=table_merge_strategy,
                    content=content,
                    table=child_block if isinstance(child_block, SemanticTable) else None,
                    image_renderer=image_renderer,
                )
                if nested_lines:
                    for nl in nested_lines:
                        if nl.strip():
                            cell_text_parts.append(prefix + "  " + nl)
                continue
            if tag != "p":
                continue
            para_elem = child
            para = (para_by_element or {}).get(id(para_elem))
            _MATH_NS = OMML_NS["m"]
            if (
                para_elem.find(f".//{{{_MATH_NS}}}oMath") is not None
                or para_elem.find(f".//{{{_MATH_NS}}}oMathPara") is not None
            ):
                formula_text = self._build_paragraph_text_with_formulas(
                    para_elem,
                    para,
                    preserve_formatting=preserve_formatting,
                    style_detector_config=self._request_policy.style_detector,
                    image_renderer=image_renderer,
                )
                if formula_text.strip():
                    cell_text_parts.append(prefix + formula_text.strip())
            elif para is not None:
                semantic_text = self._semantic_v3_recovery.render_paragraph_text(
                    para_elem,
                    emit_references=self._extensions.captions_references,
                )
                if (
                    self._extensions.captions_references
                    and semantic_text is None
                    and self._semantic_bookmark_inventory is not None
                ):
                    semantic_text = render_semantic_reference_text(
                        para_elem,
                        bookmark_inventory=self._semantic_bookmark_inventory,
                    )
                if semantic_text is not None:
                    formatted = self._extract_paragraph_text_formatted(
                        para,
                        preserve_formatting=preserve_formatting,
                        style_detector_config=self._request_policy.style_detector,
                        reference_spans=self._paragraph_reference_spans(para_elem),
                        image_renderer=image_renderer,
                    )
                else:
                    formatted = render_paragraph_runs(
                        para,
                        note_extractor=self._note_extractor,
                        preserve_formatting=preserve_formatting,
                        syntax_config=self._syntax_for_rendering(),
                        navigation=self._heading_navigation,
                        style_detector_config=self._request_policy.style_detector,
                        image_renderer=image_renderer or self._render_inline_images,
                    )
                if formatted.strip():
                    cell_text_parts.append(prefix + formatted.strip())
            else:
                semantic_text = self._semantic_v3_recovery.render_paragraph_text(
                    para_elem,
                    emit_references=self._extensions.captions_references,
                )
                if (
                    self._extensions.captions_references
                    and semantic_text is None
                    and self._semantic_bookmark_inventory is not None
                ):
                    semantic_text = render_semantic_reference_text(
                        para_elem,
                        bookmark_inventory=self._semantic_bookmark_inventory,
                    )
                text = self._extract_paragraph_text_formatted(
                    para_elem,
                    preserve_formatting=preserve_formatting,
                    style_detector_config=self._request_policy.style_detector,
                    reference_spans=self._paragraph_reference_spans(para_elem) if semantic_text is not None else None,
                    image_renderer=image_renderer,
                )
                if text.strip():
                    cell_text_parts.append(prefix + text.strip())
        # Markdown tables cannot contain literal newlines. Preserve distinct
        # Word paragraphs (and any multi-line nested content) as HTML breaks,
        # matching the readable old-system table-cell contract.
        from docwen_core.links import escape_unescaped_pipes

        cell_text = "<br>".join(
            part.replace("\r\n", "<br>").replace("\n", "<br>").replace("\r", "<br>") for part in cell_text_parts if part
        )
        return escape_unescaped_pipes(cell_text)

    def _process_table(
        self,
        tbl_element: Any,
        para_by_element: dict[int, Any] | None = None,
        _depth: int = 0,
        table_merge_strategy: str = "fill",
        content: DocxContent | None = None,
        table: SemanticTable | None = None,
        list_counter: ListCounterManager | None = None,
        image_renderer: Callable[[Any], str] | None = None,
    ) -> tuple[list[str], int]:
        """Render a semantic table with the same header boundaries used at import.

        Standalone native callers resolve those boundaries from the physical layout.
        """
        from docwen_core.docx_parsing.list_processing import ListCounterManager
        from docwen_core.docx_parsing.table_extraction import (
            docx_table_layout,
            markdown_table_lines,
            render_docx_table_rows,
        )

        counters = list_counter if list_counter is not None else ListCounterManager()
        table_metadata = (
            content.table_metadata[tbl_element]
            if content is not None
            else resolve_table_metadata(
                tbl_element,
                docx_table_layout(tbl_element),
                self._table_role_overrides.get(tbl_element),
                self._projection_diagnostics,
                "/word/document.xml",
            )
        )
        structural = table_metadata.header_rows != 1 or table_metadata.header_columns > 0
        if not self._extensions.structural_tables:
            if (
                structural
                or table_metadata.repeat_header == "always"
                or any(node.tag.rsplit("}", 1)[-1] in {"gridSpan", "hMerge", "vMerge"} for node in tbl_element.iter())
            ):
                self._record_extension_loss(
                    "structural_tables",
                    "Merged cells, header roles or repeating-header policy were flattened to a standard Markdown table.",
                )
            structural = False
            if table_merge_strategy == "marker":
                table_merge_strategy = "fill"
        use_merge_markers = self._extensions.structural_tables

        def project(cell: Any, row_index: int, anchor: SemanticTableCell | None = None) -> str:
            return self._get_cell_text(
                cell,
                para_by_element,
                list_counter=counters,
                _depth=_depth,
                table_merge_strategy=table_merge_strategy,
                preserve_formatting=self._preserve_table_header_formatting
                if row_index == 0
                else self._preserve_formatting,
                content=content,
                anchor=anchor,
                image_renderer=image_renderer,
            )

        strategy = "marker" if use_merge_markers else table_merge_strategy
        if content is not None and table is not None:
            from docwen_core.docx_parsing.table_extraction import MAX_DOCX_GRID_CELLS, DocxTableGeometryError
            from docwen_core.export_semantics import render_table_semantic_grid

            if table.row_count * table.column_count > MAX_DOCX_GRID_CELLS:
                raise DocxTableGeometryError("grid_budget_exceeded", "DOCX table exceeds Markdown output budget.")
            values = {}
            covered_text = {}
            for anchor in table.cells:
                content.check()
                native = content.native(anchor)
                if native is None:
                    # A sparse grid offset fills positions without authoring a cell.
                    continue
                values[anchor.row, anchor.column] = project(native, anchor.row, anchor)
                if (
                    strategy == "fill"
                    and (anchor.row_span > 1 or anchor.column_span > 1)
                    and any(True for child in leaves(anchor.blocks) for _ in images(child))
                ):
                    covered_text[anchor.row, anchor.column] = escape_ocr_text(anchor.plain_text()).replace("\n", "<br>")
            grid = table_grid(table, values)
            rendered = render_table_semantic_grid(grid, strategy=strategy, cancel_check=content.check)
            for row, entries in zip(grid, rendered, strict=True):
                for cell in row:
                    if use_merge_markers and not cell.is_covered and entries[cell.col] in {"<", "^"}:
                        entries[cell.col] = "\\" + entries[cell.col]
                    elif strategy == "fill" and cell.is_covered:
                        entries[cell.col] = covered_text.get((cell.anchor_row, cell.anchor_col), entries[cell.col])
        else:
            rendered = render_docx_table_rows(
                tbl_element,
                cell_text_resolver=lambda cell, row, col: project(cell, row),
                strategy=strategy,
                escape_literal_merge_markers=use_merge_markers,
            )
        lines = markdown_table_lines(
            rendered,
            header_rows=table_metadata.header_rows if structural else 1,
            header_columns=table_metadata.header_columns if structural else 0,
        )
        if lines:
            lines.append("")
        return lines, 0

    def _record_extension_loss(self, name: str, message: str) -> None:
        code = f"docwen.conversion.markdown_extension.{name}.flattened"
        if not any(item[0] == code for item in self._resolved_v4_diagnostics):
            self._resolved_v4_diagnostics.append((code, message, "word/document.xml"))
