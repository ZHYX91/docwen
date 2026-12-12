"""MarkdownPlugin — entry point for docwen_plugin_markdown.

Implements the ``ConverterPlugin`` protocol from ``docwen_core``.
Handles Markdown → DOCX/WPS/XLSX/CSV conversion and heading numbering.

The plugin:
- Only depends on ``docwen_core``, ``python-docx``, ``openpyxl``, and ``mistune``.
- Does NOT import runtime, application, gui, cli, or other plugins.
- Writes output to staging via ``WorkspaceHandle``.
- Returns ``ConversionResult`` with ``ArtifactManifest`` entries.
- The runtime ``OutputFinalizer`` performs final placement.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, cast

from docwen_plugin_markdown.manifest import build_manifest

if TYPE_CHECKING:
    from collections.abc import Callable, Mapping

    from docwen_core.markdown_analysis import MarkdownAnalysis, MarkdownSource
    from docwen_core.models.manifest import PluginManifest
    from docwen_core.models.result import ConversionResult
    from docwen_core.protocols.execution_context import DocumentStyleConverterContext, PluginExecutionContext
    from docwen_core.text.heading_numbering import HeadingCleanupRules


class MarkdownPlugin:
    """Plugin that converts Markdown to DOCX, XLSX, CSV and processes heading numbering.

    Satisfies the ``ConverterPlugin`` protocol.

    All 9 routes assigned by route_matrix.csv are declared in the manifest.
    Implemented routes:
      - markdown → docx  (MdToDocxConverter)
      - markdown → xlsx  (MdToXlsxConverter)
      - markdown → csv   (MdToCsvConverter)
      - markdown → doc/odt/rtf/wps/pdf/xls/ods (MarkdownOfficeBridgeConverter)
      - process_md_numbering (MdNumberingProcessor)
    """

    plugin_id: str
    _manifest: PluginManifest | None

    def __init__(self) -> None:
        self.plugin_id = "docwen_plugin_markdown"
        self._manifest = None

    @property
    def manifest(self) -> PluginManifest:
        """Return the plugin manifest (lazy-built)."""
        if self._manifest is None:
            self._manifest = build_manifest()
        return self._manifest

    @staticmethod
    def analyze_markdown(
        source: MarkdownSource,
        *,
        options: Mapping[str, object],
        config: object,
        template_bytes: bytes,
        cancellation_check: Callable[[], None] | None = None,
        numbering_registry: object = None,
        heading_cleanup_rules: HeadingCleanupRules = (),
        locale: str = "",
    ) -> MarkdownAnalysis:
        from docwen_plugin_markdown.to_docx.analysis import analyze_markdown

        return analyze_markdown(
            source,
            options=options,
            config=config,
            template_bytes=template_bytes,
            cancellation_check=cancellation_check,
            numbering_registry=numbering_registry,
            heading_cleanup_rules=heading_cleanup_rules,
            locale=locale,
        )

    def can_handle(self, source_format: str, target_format: str, action_name: str = "") -> bool:
        return self.manifest.declares_route(source_format, target_format, action_name)

    def convert(self, context: PluginExecutionContext) -> ConversionResult:
        """Dispatch to the appropriate converter based on source/target/action.

        Implemented routes:
          - markdown → docx  (MdToDocxConverter)
          - markdown → xlsx  (MdToXlsxConverter)
          - markdown → csv   (MdToCsvConverter)
          - markdown → doc/odt/rtf/wps/pdf/xls/ods (MarkdownOfficeBridgeConverter)
          - process_md_numbering (MdNumberingProcessor)
        """
        # Typed inputs retain caller order. Resources and numbering plans may
        # precede the document; only its declared role owns route selection.
        input_ref = next(
            (item for item in context.request.input_refs if item.input_role in {"source", "neutral_document"}),
            None,
        )
        source = input_ref.format if input_ref is not None else ""
        target = context.request.target_format
        action = context.request.action_name

        # Core admission assigns plain text to the Markdown workflow. Match
        # the resolver's category fallback without changing the detected format
        # or inferring execution behavior from the filename declaration.
        admitted_markdown_text = source == "txt" and input_ref is not None and input_ref.category == "markdown"
        source_format = "markdown" if source == "markdown" or admitted_markdown_text else source

        if source == "clipboard_document":
            from docwen_plugin_markdown.structured_clipboard import (
                convert_clipboard_document_to_csv,
                convert_clipboard_document_to_docx,
                convert_clipboard_document_to_markdown,
                convert_clipboard_document_to_xlsx,
            )

            if target == "docx":
                return convert_clipboard_document_to_docx(context)
            if target == "xlsx":
                return convert_clipboard_document_to_xlsx(context)
            if target == "md":
                return convert_clipboard_document_to_markdown(context)
            if target == "csv":
                return convert_clipboard_document_to_csv(context)

        # ── Action: MD numbering ─────────────────────────────────
        if action == "process_md_numbering":
            from docwen_plugin_markdown.numbering.converter import MdNumberingProcessor

            return MdNumberingProcessor().convert(context)

        # ── Markdown → DOCX ──────────────────────────────────────
        if source_format == "markdown" and target == "docx":
            from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter

            return MdToDocxConverter().convert(self._document_style_context(context))

        # ── Markdown → XLSX ──────────────────────────────────────
        if source_format == "markdown" and target == "xlsx":
            from docwen_plugin_markdown.to_spreadsheet.converter import MdToXlsxConverter

            return MdToXlsxConverter().convert(context)

        # ── Markdown → CSV ───────────────────────────────────────
        if source_format == "markdown" and target == "csv":
            from docwen_plugin_markdown.to_spreadsheet.converter import MdToCsvConverter

            return MdToCsvConverter().convert(context)

        # ── Markdown → DOC/ODT/RTF/WPS/PDF/XLS/ODS via Office bridge ─────
        if source_format == "markdown" and target in (
            "doc",
            "odt",
            "rtf",
            "wps",
            "pdf",
            "xls",
            "ods",
        ):
            from docwen_plugin_markdown.office_bridge.converter import MarkdownOfficeBridgeConverter

            return MarkdownOfficeBridgeConverter().convert(context, target)

        # ── Fallback ─────────────────────────────────────────────
        return self._unsupported_route(context, f"{source}→{target}")

    @staticmethod
    def _document_style_context(context: PluginExecutionContext) -> DocumentStyleConverterContext:
        """Narrow a full plugin context only after the route requires DOCX styles."""

        if context.document_style_catalog is None:
            raise RuntimeError("DOCX route did not receive its request-owned document style catalog")
        return cast("DocumentStyleConverterContext", context)

    @staticmethod
    def _unsupported_route(context: PluginExecutionContext, route_label: str) -> ConversionResult:
        from docwen_core.models.result import (
            ConversionDiagnostic,
            ConversionErrorInfo,
            ConversionResult,
        )

        msg = f"{route_label} is not an executable Markdown route."
        return ConversionResult(
            task_id=context.request.request_id,
            success=False,
            error=ConversionErrorInfo(
                error_type="unsupported_route",
                message=msg,
                diagnostic_code="MD-UNSUPPORTED-ROUTE",
            ),
            diagnostics=[
                ConversionDiagnostic(
                    level="error",
                    message=msg,
                    code="MD-UNSUPPORTED-ROUTE",
                )
            ],
        )
