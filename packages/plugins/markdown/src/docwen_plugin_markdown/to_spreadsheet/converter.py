"""MD → XLSX / CSV converters — extract Markdown tables to spreadsheet formats."""

from __future__ import annotations

import re
import secrets
import time
from contextlib import ExitStack
from pathlib import Path
from typing import TYPE_CHECKING
from urllib.parse import unquote

from openpyxl import Workbook
from openpyxl.styles import Alignment

from docwen_core.errors import CancellationRequested
from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links import process_markdown_links, split_markdown_inline_segments, split_yaml_front_matter_source
from docwen_core.markdown_extensions import resolve_markdown_extensions
from docwen_core.models.artifact import (
    ARTIFACT_KIND_PRIMARY,
    ArtifactManifest,
)
from docwen_core.models.result import (
    ConversionDiagnostic,
    ConversionErrorInfo,
    ConversionMetrics,
    ConversionResult,
)
from docwen_core.spreadsheet_package import preflight_worksheet_allocations
from docwen_core.spreadsheet_projection import (
    MAX_SPREADSHEET_PROJECTION_CELLS,
    DelimitedWrite,
    WorksheetValueView,
    ordinary_worksheets,
    plan_delimited_projection,
    write_delimited_projection,
)
from docwen_plugin_markdown.common_utils import (
    conversion_error_text,
    has_synthetic_source,
    link_source_path,
    parse_md_tables,
    parse_raw_md_tables,
    read_input_markdown,
    write_table_to_csv,
)
from docwen_plugin_markdown.renderer_inlines import plain_link_label
from docwen_plugin_markdown.template_policy import template_list_separator
from docwen_plugin_markdown.to_spreadsheet.image_plan import XlsxImageTextPlan, image_scope_without_literal_collision
from docwen_plugin_markdown.to_spreadsheet.links import SpreadsheetLinks
from docwen_plugin_markdown.to_spreadsheet.losses import SpreadsheetLosses
from docwen_plugin_markdown.to_spreadsheet.template_xlsx import (
    _HTML_BREAK_RE,
    _plain_text_from_markup,
    _plan_rectangular_merges,
    _restore_escaped_merge_marker_literals,
    build_template_workbook,
    process_image_placeholders,
)
from docwen_plugin_markdown.xlsx_template import save_xlsx_workbook
from docwen_plugin_markdown.xlsx_text import XlsxCellTextTooLongError

if TYPE_CHECKING:
    from docwen_core.protocols.execution_context import ConverterContext

MEDIA_TYPE_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MEDIA_TYPE_CSV = "text/csv"
_IMAGE_PLACEHOLDER_RE = re.compile(r"\{\{IMAGE:([^}]+)\}\}")
_ESCAPED_BREAK_RE = re.compile(r"\\(<br\s*)(?:\\?(/))?\\?>", re.IGNORECASE)


def _xlsx_table_text(value: str) -> str:
    """Project standalone HTML breaks while keeping code and other markup literal."""
    if "<br" not in value.lower():
        return _restore_escaped_merge_marker_literals(value)
    parts: list[str] = []
    for part, protected in split_markdown_inline_segments(value):
        if protected:
            parts.append("\n" if _HTML_BREAK_RE.fullmatch(part) else part)
        else:
            literal = _ESCAPED_BREAK_RE.sub(r"\1\2>", part)
            parts.append(_restore_escaped_merge_marker_literals(literal))
    return "".join(parts)


def _source_stem(context: ConverterContext) -> str:
    """Use the declared document name instead of a private staging filename."""
    return context.request.source_stem


def _request_link_config(context: ConverterContext) -> LinkRuntimeConfig:
    """Project the active request's read-only ``link`` snapshot."""
    raw_config = context.config.get("link", {})
    if not isinstance(raw_config, dict):
        raw_config = {}
    return LinkRuntimeConfig.from_config(raw_config)


def _image_placeholder_re(image_scope: str | None) -> re.Pattern[str]:
    if image_scope is None:
        return _IMAGE_PLACEHOLDER_RE
    return re.compile(rf"\{{\{{IMAGE@{re.escape(image_scope)}:([^{{}}\r\n]+)\}}\}}")


def _csv_image_fallbacks(
    content: str,
    *,
    image_scope: str | None = None,
) -> str:
    """Downgrade binary image placeholders to portable filename text for CSV."""

    def _filename(match: re.Match[str]) -> str:
        payload = match.group(1).replace(r"\|", "|")
        image_path = payload.split("|", 1)[0].strip().replace("\\", "/")
        if image_scope is not None:
            image_path = unquote(image_path)
        return image_path.rsplit("/", 1)[-1]

    return _image_placeholder_re(image_scope).sub(_filename, content)


def _csv_safe_sheet_name(sheet_name: str) -> str:
    """Return a stable, filesystem-safe sheet-name fragment for CSV filenames."""
    cleaned = re.sub(r"[\\/:*?\"<>|]+", "_", sheet_name.strip().replace(" ", "_"))
    cleaned = cleaned.strip("._")
    return cleaned or "Sheet"


class MdToXlsxConverter:
    """Convert Markdown tables to an XLSX spreadsheet.

    Each Markdown table becomes a separate sheet in the workbook.
    Table headings become the header row in each sheet.
    """

    def convert(self, context: ConverterContext) -> ConversionResult:
        t_start = time.monotonic()
        task_id = context.request.request_id
        cancellable = context.cancellation
        logger = context.logger
        progress = context.progress
        workspace = context.workspace
        losses = SpreadsheetLosses(
            comments=bool(context.config.get("conversion.loss_comments", True)),
            messages=getattr(context, "loss_messages", {}),
            include_source_content=not has_synthetic_source(context.request),
        )

        try:
            cancellable.check()

            # ── Read input ──────────────────────────────────────────
            input_path = workspace.input_path
            progress.report_progress(5.0, "Reading Markdown input")
            content, input_bytes = read_input_markdown(input_path)
            yaml_front, markdown_body = split_yaml_front_matter_source(content)
            extensions = resolve_markdown_extensions(context.request.options, context.config, direction="input")
            structural_tables = extensions.structural_tables
            image_scope = secrets.token_urlsafe(24)
            image_scope = image_scope_without_literal_collision(image_scope, content + _plain_text_from_markup(content))
            links = SpreadsheetLinks(
                link_source_path(context.request, input_path),
                _request_link_config(context),
                native=True,
            )
            markdown_body = process_markdown_links(
                markdown_body,
                link_source_path(context.request, input_path),
                include_front_matter=False,
                link_config=_request_link_config(context),
                target_format="xlsx",
                literal_projection=links.issue_literal,
                markdown_text_renderer=plain_link_label,
                hyperlink_projection=links.issue,
                table_safe=True,
                temp_dir=str(workspace.staging_dir),
                image_scope=image_scope,
                extended_headings=extensions.extended_headings,
                structural_tables=structural_tables,
            )
            content = yaml_front + markdown_body

            # ── Build XLSX workbook ─────────────────────────────────
            cancellable.check()
            progress.report_progress(50.0, "Building XLSX workbook")

            template_name = str(getattr(context.request, "options", {}).get("template_name", "") or "").strip()
            template_stats: dict[str, int] = {}
            if template_name:
                template_path = Path(template_name)
                if not template_path.is_file():
                    message = f"MD→XLSX template file not found: {template_name}"
                    logger.warning(message)
                    return ConversionResult(
                        task_id=task_id,
                        success=False,
                        error=ConversionErrorInfo(
                            error_type="invalid_input",
                            message=message,
                            diagnostic_code="MD2XLSX-TEMPLATE-NOT-FOUND",
                        ),
                        metrics=ConversionMetrics(duration_ms=(time.monotonic() - t_start) * 1000.0),
                        diagnostics=[
                            ConversionDiagnostic(
                                level="error",
                                message=message,
                                code="MD2XLSX-TEMPLATE-NOT-FOUND",
                            )
                        ],
                    )
                wb, template_stats = build_template_workbook(
                    content,
                    template_path,
                    source_stem=_source_stem(context),
                    cancel_check=cancellable.check,
                    image_scope=image_scope,
                    list_separator=template_list_separator(context.config),
                    yaml_value_projector=links.project,
                    cell_value_writer=losses.writer(links.write_cell, links.loss_projection),
                    header_value_projector=links.restore,
                    protected_cell_handler=losses.protected,
                    merge_loss_handler=losses.merge_failed,
                    structural_tables=structural_tables,
                )
                actual_table_count = template_stats.get("table_count", 0)
            else:
                # ── Parse tables ────────────────────────────────────
                cancellable.check()
                progress.report_progress(30.0, "Parsing Markdown tables")
                tables = parse_raw_md_tables(
                    markdown_body,
                    preserve_merge_marker_escapes=True,
                    structural_tables=structural_tables,
                )

                if not tables:
                    # Create an empty workbook for MDs with no tables
                    tables = [{"headers": [], "rows": [], "all_rows": []}]
                    actual_table_count = 0
                else:
                    actual_table_count = len(tables)

                image_plan = XlsxImageTextPlan(losses.writer(links.write_cell, links.loss_projection))
                wb = Workbook()
                # Remove default sheet
                wb.remove(wb.active)  # pyright: ignore[reportArgumentType]

                for idx, table in enumerate(tables):
                    sheet_name = f"Table_{idx + 1}" if idx > 0 else "Sheet1"
                    ws = wb.create_sheet(title=sheet_name[:31])
                    source_rows = list(table.get("all_rows") or [])
                    if not source_rows:
                        headers = list(table.get("headers") or [])
                        source_rows = ([headers] if headers else []) + list(table.get("rows") or [])

                    for row_idx, row in enumerate(source_rows, 1):
                        cancellable.check()
                        for col_idx, raw_value in enumerate(row, 1):
                            value = _xlsx_table_text(str(raw_value))
                            cell = ws.cell(row=row_idx, column=col_idx)
                            image_plan.assign(cell, value)
                            if "\n" in value:
                                cell.alignment = Alignment(wrap_text=True)

                    if structural_tables and bool(table.get("structural")):
                        merge_regions, _ = _plan_rectangular_merges(
                            [[str(value) for value in row] for row in source_rows],
                            on_invalid=lambda row, col, ws=ws, source_rows=source_rows: losses.merge_failed(
                                ws.cell(row + 1, col + 1), str(source_rows[row][col])
                            ),
                        )
                        for start_row, start_col, end_row, end_col in merge_regions:
                            ws.merge_cells(
                                start_row=start_row + 1,
                                start_column=start_col + 1,
                                end_row=end_row + 1,
                                end_column=end_col + 1,
                            )

                process_image_placeholders(
                    wb,
                    input_path,
                    image_scope=image_scope,
                    image_plan=image_plan,
                )

            # ── Write to staging ────────────────────────────────────
            cancellable.check()
            progress.report_progress(80.0, "Writing XLSX to staging")

            output_path = workspace.create_artifact_path(ARTIFACT_KIND_PRIMARY, ".xlsx")
            input_stem = _source_stem(context)
            suggested_name = f"{input_stem}.xlsx"

            links.materialize(wb)
            losses.record_written_formulas()
            save_xlsx_workbook(wb, output_path)

            output_bytes = Path(output_path).stat().st_size

            # ── Register artifact ───────────────────────────────────
            artifact = ArtifactManifest(
                artifact_id=f"{task_id}-xlsx",
                kind=ARTIFACT_KIND_PRIMARY,
                staging_path=output_path,
                suggested_name=suggested_name,
                media_type=MEDIA_TYPE_XLSX,
                is_primary=True,
                metadata={
                    "source_format": "markdown",
                    "target_format": "xlsx",
                    "sheet_count": len(wb.sheetnames),
                    "table_count": actual_table_count,
                    **({"template_name": template_name, **template_stats} if template_name else {}),
                },
            )
            workspace.add_artifact(artifact)

            elapsed_ms = (time.monotonic() - t_start) * 1000.0
            progress.report_progress(100.0, "Done")

            logger.info(f"MD→XLSX complete: {input_path} → {suggested_name} ({actual_table_count} table(s))")

            return ConversionResult(
                task_id=task_id,
                success=True,
                artifacts=[artifact],
                metrics=ConversionMetrics(
                    duration_ms=elapsed_ms,
                    input_bytes=input_bytes,
                    output_bytes=output_bytes,
                ),
                diagnostics=[
                    *losses.diagnostics,
                    ConversionDiagnostic(
                        level="info",
                        message=(f"MD→XLSX conversion successful ({actual_table_count} table(s))"),
                        code="MD2XLSX-OK",
                    ),
                ],
            )

        except CancellationRequested:
            raise
        except XlsxCellTextTooLongError as exc:
            message = str(exc)
            logger.warning(message)
            return ConversionResult(
                task_id=task_id,
                success=False,
                error=ConversionErrorInfo(
                    error_type="conversion_failed",
                    message=message,
                    diagnostic_code="MD2XLSX-CELL-TEXT-TOO-LONG",
                ),
                metrics=ConversionMetrics(duration_ms=(time.monotonic() - t_start) * 1000.0),
                diagnostics=[
                    ConversionDiagnostic(
                        level="error",
                        message=message,
                        code="MD2XLSX-CELL-TEXT-TOO-LONG",
                        location=f"{exc.sheet}!R{exc.row}C{exc.column}",
                    )
                ],
            )
        except Exception as exc:
            elapsed_ms = (time.monotonic() - t_start) * 1000.0
            error_text = conversion_error_text(context.request, exc)
            logger.error(f"MD→XLSX failed: {error_text}")
            return ConversionResult(
                task_id=task_id,
                success=False,
                error=ConversionErrorInfo(
                    error_type="conversion_failed",
                    message=error_text,
                    diagnostic_code="MD2XLSX-ERROR",
                ),
                metrics=ConversionMetrics(duration_ms=elapsed_ms),
                diagnostics=[
                    ConversionDiagnostic(
                        level="error",
                        message=f"MD→XLSX conversion failed: {error_text}",
                        code="MD2XLSX-ERROR",
                    )
                ],
            )


class MdToCsvConverter:
    """Convert Markdown tables to CSV files.

    Each Markdown table becomes a separate CSV file.
    Multiple tables produce multiple artifacts.
    """

    def convert(self, context: ConverterContext) -> ConversionResult:
        t_start = time.monotonic()
        task_id = context.request.request_id
        cancellable = context.cancellation
        logger = context.logger
        progress = context.progress
        workspace = context.workspace
        losses = SpreadsheetLosses(
            comments=False,
            messages=getattr(context, "loss_messages", {}),
            include_source_content=not has_synthetic_source(context.request),
        )

        try:
            cancellable.check()

            # ── Read input ──────────────────────────────────────────
            input_path = workspace.input_path
            progress.report_progress(5.0, "Reading Markdown input")
            content, input_bytes = read_input_markdown(input_path)
            yaml_front, markdown_body = split_yaml_front_matter_source(content)
            extensions = resolve_markdown_extensions(context.request.options, context.config, direction="input")
            structural_tables = extensions.structural_tables
            image_scope = secrets.token_urlsafe(24)
            image_scope = image_scope_without_literal_collision(image_scope, content + _plain_text_from_markup(content))
            links = SpreadsheetLinks(
                link_source_path(context.request, input_path),
                _request_link_config(context),
                native=False,
            )
            markdown_body = process_markdown_links(
                markdown_body,
                link_source_path(context.request, input_path),
                include_front_matter=False,
                link_config=_request_link_config(context),
                target_format="csv",
                literal_projection=links.issue_literal,
                markdown_text_renderer=plain_link_label,
                table_safe=True,
                temp_dir=str(workspace.staging_dir),
                image_scope=image_scope,
                extended_headings=extensions.extended_headings,
                structural_tables=structural_tables,
            )
            markdown_body = _csv_image_fallbacks(
                markdown_body,
                image_scope=image_scope,
            )
            content = yaml_front + markdown_body

            template_name = str(getattr(context.request, "options", {}).get("template_name", "") or "").strip()
            if template_name:
                template_path = Path(template_name)
                if not template_path.is_file():
                    message = f"MD→CSV template file not found: {template_name}"
                    logger.warning(message)
                    return ConversionResult(
                        task_id=task_id,
                        success=False,
                        error=ConversionErrorInfo(
                            error_type="invalid_input",
                            message=message,
                            diagnostic_code="MD2CSV-TEMPLATE-NOT-FOUND",
                        ),
                        metrics=ConversionMetrics(duration_ms=(time.monotonic() - t_start) * 1000.0),
                        diagnostics=[
                            ConversionDiagnostic(
                                level="error",
                                message=message,
                                code="MD2CSV-TEMPLATE-NOT-FOUND",
                            )
                        ],
                    )

                cancellable.check()
                progress.report_progress(45.0, "Building XLSX template workbook")
                preflight_worksheet_allocations(
                    template_path, cancel_check=cancellable.check, limit=MAX_SPREADSHEET_PROJECTION_CELLS
                )
                workbook, template_stats = build_template_workbook(
                    content,
                    template_path,
                    source_stem=_source_stem(context),
                    cancel_check=cancellable.check,
                    image_scope=image_scope,
                    list_separator=template_list_separator(context.config),
                    yaml_value_projector=links.project,
                    cell_value_writer=losses.writer(links.write_cell, links.loss_projection),
                    header_value_projector=links.restore,
                    protected_cell_handler=losses.protected,
                    merge_loss_handler=losses.merge_failed,
                    structural_tables=structural_tables,
                )
                try:
                    links.materialize(workbook)
                    losses.record_written_formulas()
                    return self._convert_template_workbook_to_csv_artifacts(
                        workbook=workbook,
                        template_stats=template_stats,
                        context=context,
                        input_path=input_path,
                        input_bytes=input_bytes,
                        t_start=t_start,
                        template_name=template_name,
                        losses=losses,
                    )
                finally:
                    workbook.close()

            # ── Parse tables ────────────────────────────────────────
            cancellable.check()
            progress.report_progress(30.0, "Parsing Markdown tables")
            tables = parse_md_tables(
                markdown_body,
                structural_tables=structural_tables,
            )

            if not tables:
                return ConversionResult(
                    task_id=task_id,
                    success=False,
                    error=ConversionErrorInfo(
                        error_type="conversion_failed",
                        message="No tables found in Markdown input",
                        diagnostic_code="MD2CSV-NO-TABLES",
                    ),
                    metrics=ConversionMetrics(duration_ms=(time.monotonic() - t_start) * 1000.0),
                    diagnostics=[
                        ConversionDiagnostic(
                            level="error",
                            message="No tables found in Markdown input",
                            code="MD2CSV-NO-TABLES",
                        )
                    ],
                )

            # ── Write each table to a CSV in staging ─────────────────
            cancellable.check()
            progress.report_progress(50.0, "Writing CSV files to staging")

            input_stem = _source_stem(context)
            artifacts: list[ArtifactManifest] = []
            total_output_bytes = 0

            for idx, table in enumerate(tables):
                cancellable.check()
                suffix = f"_{idx + 1}.csv" if idx > 0 else ".csv"
                csv_path = workspace.create_artifact_path(ARTIFACT_KIND_PRIMARY, suffix)
                suggested = f"{input_stem}_{idx + 1}.csv" if idx > 0 else f"{input_stem}.csv"

                if structural_tables and table.get("structural"):
                    merge_rows = table.get("all_rows") or []
                    regions, _ = _plan_rectangular_merges(merge_rows)
                    for r1, c1, r2, c2 in regions:
                        losses.merge_to_csv(f"{suggested}!R{r1 + 1}C{c1 + 1}:R{r2 + 1}C{c2 + 1}")
                rows = table.get("all_rows") or ([table["headers"]] + table["rows"])
                for row_index, row in enumerate(rows, 1):
                    for column_index, value in enumerate(row, 1):
                        losses.formulas(links.loss_projection(value), f"{suggested}!R{row_index}C{column_index}")
                table = {
                    key: [links.restore(value) for value in values]
                    if key == "headers"
                    else [[links.restore(value) for value in row] for row in values]
                    for key, values in table.items()
                    if key in ("headers", "rows", "all_rows")
                }
                write_table_to_csv(table, csv_path)

                file_bytes = Path(csv_path).stat().st_size
                total_output_bytes += file_bytes

                artifact = ArtifactManifest(
                    artifact_id=f"{task_id}-csv-{idx}",
                    kind=ARTIFACT_KIND_PRIMARY,
                    staging_path=csv_path,
                    suggested_name=suggested,
                    media_type=MEDIA_TYPE_CSV,
                    is_primary=(idx == 0),
                    metadata={
                        "source_format": "markdown",
                        "target_format": "csv",
                        "table_index": idx,
                        "row_count": len(table["rows"]),
                        "header_count": len(table["headers"]),
                    },
                )
                workspace.add_artifact(artifact)
                artifacts.append(artifact)

            elapsed_ms = (time.monotonic() - t_start) * 1000.0
            progress.report_progress(100.0, "Done")

            logger.info(f"MD→CSV complete: {input_path} → {len(artifacts)} file(s), {len(tables)} table(s)")

            return ConversionResult(
                task_id=task_id,
                success=True,
                artifacts=artifacts,
                metrics=ConversionMetrics(
                    duration_ms=elapsed_ms,
                    input_bytes=input_bytes,
                    output_bytes=total_output_bytes,
                ),
                diagnostics=[
                    *losses.diagnostics,
                    ConversionDiagnostic(
                        level="info",
                        message=(f"MD→CSV conversion successful ({len(tables)} table(s))"),
                        code="MD2CSV-OK",
                    ),
                ],
            )

        except CancellationRequested:
            raise
        except Exception as exc:
            elapsed_ms = (time.monotonic() - t_start) * 1000.0
            error_text = conversion_error_text(context.request, exc)
            logger.error(f"MD→CSV failed: {error_text}")
            return ConversionResult(
                task_id=task_id,
                success=False,
                error=ConversionErrorInfo(
                    error_type="conversion_failed",
                    message=error_text,
                    diagnostic_code=getattr(exc, "diagnostic_code", "MD2CSV-ERROR"),
                ),
                metrics=ConversionMetrics(duration_ms=elapsed_ms),
                diagnostics=[
                    ConversionDiagnostic(
                        level="error",
                        message=f"MD→CSV conversion failed: {error_text}",
                        code=getattr(exc, "diagnostic_code", "MD2CSV-ERROR"),
                    )
                ],
            )

    def _convert_template_workbook_to_csv_artifacts(
        self,
        *,
        workbook,
        template_stats: dict[str, int],
        context: ConverterContext,
        input_path: str,
        input_bytes: int,
        t_start: float,
        template_name: str,
        losses: SpreadsheetLosses,
    ) -> ConversionResult:
        task_id = context.request.request_id
        cancellable = context.cancellation
        logger = context.logger
        progress = context.progress
        workspace = context.workspace

        input_stem = _source_stem(context)
        artifacts: list[ArtifactManifest] = []
        total_output_bytes = 0
        writes: list[DelimitedWrite] = []

        cancellable.check()
        progress.report_progress(70.0, "Writing template workbook sheets to CSV")

        worksheets = ordinary_worksheets(workbook.worksheets)
        projections = plan_delimited_projection(
            (WorksheetValueView(ws.title, ws.max_row, ws.max_column, ws._cells) for ws in worksheets),
            cancel_check=cancellable.check,
            limit=MAX_SPREADSHEET_PROJECTION_CELLS,
        )
        with ExitStack() as pending:
            for idx, (worksheet, projection) in enumerate(zip(worksheets, projections, strict=True)):
                cancellable.check()
                sheet_name = worksheet.title
                csv_path = workspace.create_artifact_path(ARTIFACT_KIND_PRIMARY, f"_{idx}.csv")
                safe_sheet = _csv_safe_sheet_name(sheet_name)
                suggested = f"{input_stem}_{safe_sheet}.csv"

                for merged_range in worksheet.merged_cells.ranges:
                    losses.merge_to_csv(f"{suggested}!{merged_range}")
                written = write_delimited_projection(projection, csv_path, cancel_check=cancellable.check)
                writes.append(written)
                pending.callback(written.cleanup)

                cancellable.check()
                file_bytes = Path(csv_path).stat().st_size
                total_output_bytes += file_bytes

                artifact = ArtifactManifest(
                    artifact_id=f"{task_id}-csv-template-{idx}",
                    kind=ARTIFACT_KIND_PRIMARY,
                    staging_path=csv_path,
                    suggested_name=suggested,
                    media_type=MEDIA_TYPE_CSV,
                    is_primary=(idx == 0),
                    metadata={
                        "source_format": "markdown",
                        "target_format": "csv",
                        "template_name": template_name,
                        "sheet_name": sheet_name,
                        "sheet_index": idx,
                        "sheet_count": len(worksheets),
                        **template_stats,
                    },
                )
                artifacts.append(artifact)

            cancellable.check()
            for written in writes:
                written.validate()
            for artifact in artifacts:
                workspace.add_artifact(artifact)
            pending.pop_all()

        elapsed_ms = (time.monotonic() - t_start) * 1000.0
        progress.report_progress(100.0, "Done")
        logger.info(f"MD→CSV template chain complete: {input_path} ({len(artifacts)} sheet(s))")

        return ConversionResult(
            task_id=task_id,
            success=True,
            artifacts=artifacts,
            metrics=ConversionMetrics(
                duration_ms=elapsed_ms,
                input_bytes=input_bytes,
                output_bytes=total_output_bytes,
            ),
            diagnostics=[
                *losses.diagnostics,
                ConversionDiagnostic(
                    level="info",
                    message=(f"MD→CSV template conversion successful ({len(artifacts)} sheet(s))"),
                    code="MD2CSV-TEMPLATE-OK",
                ),
            ],
        )
