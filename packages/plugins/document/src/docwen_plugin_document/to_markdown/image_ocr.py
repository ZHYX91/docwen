"""DOCX image OCR state scoped to one conversion."""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any

from docwen_core.export_semantics import TableMergeRegion, build_table_semantic_grid
from docwen_core.models.semantic_document import (
    SemanticBlock,
    SemanticDiagnostic,
    SemanticGeneratedSource,
    SemanticImage,
    SemanticOCR,
    SemanticParagraph,
    SemanticTable,
    SemanticTableCell,
    SemanticText,
)
from docwen_core.text.ocr import OcrOutcome, OcrStatus
from docwen_core.text.ocr_markdown import escape_ocr_text, render_ocr_table
from docwen_core.text.table_recognition import OcrTable, TableRecognitionOutcome
from docwen_plugin_document.to_markdown.content_tree import images


class ImageOcrState:
    """A request fixes the RapidOCR slot, pinned table models and preprocessing."""

    def __init__(self) -> None:
        self.results: dict[tuple[bytes, str, str, str, bool], tuple[OcrOutcome, TableRecognitionOutcome]] = {}

    @staticmethod
    def key(
        path: str, source_format: str, language: str, locale: str, tables: bool
    ) -> tuple[bytes, str, str, str, bool]:
        with Path(path).open("rb") as stream:
            digest = hashlib.file_digest(stream, "sha256").digest()
        return digest, source_format, language, locale, tables


def semantic_ocr(outcome: OcrOutcome, table: TableRecognitionOutcome) -> SemanticOCR:
    """Copy recognized nodes per occurrence even on a recognition cache hit."""
    diagnostic = None
    if table.fallback_required:
        diagnostic = SemanticDiagnostic(
            "warning", table.diagnostic_code, "Plain OCR retained for failed crops.", str(table.failed_crops)
        )
    if not outcome.recognized_text and not table.recognized_table:
        if outcome.status in {OcrStatus.NO_TEXT, OcrStatus.SUCCESS}:
            return SemanticOCR("empty")
        return SemanticOCR("failed", diagnostic=SemanticDiagnostic("warning", outcome.status.value, "OCR unavailable."))

    def text(value: str) -> SemanticParagraph:
        return SemanticParagraph((SemanticText(value, source=SemanticGeneratedSource("ocr")),))

    if not table.recognized_table:
        return SemanticOCR("recognized", (text(outcome.recognized_text),), diagnostic)
    blocks: list[SemanticBlock] = []
    for part in table.blocks:
        if isinstance(part, OcrTable):
            cells = tuple(
                SemanticTableCell(
                    cell.row,
                    cell.col,
                    (text(cell.display_text),),
                    row_span=cell.rowspan,
                    column_span=cell.colspan,
                )
                for row in part.grid
                for cell in row
                if not cell.is_covered
            )
            blocks.append(
                SemanticTable(len(part.grid), len(part.grid[0]), cells, source=SemanticGeneratedSource("ocr-table"))
            )
        else:
            blocks.append(text(part.text))
    return SemanticOCR("recognized", tuple(blocks), diagnostic)


def table_grid(table: SemanticTable, values: dict[tuple[int, int], str]):
    """Project real anchors (including empty strings), leaving omitted positions unmerged."""
    return build_table_semantic_grid(
        row_count=table.row_count,
        col_count=table.column_count,
        cell_text_by_position=values,
        merge_regions=[
            TableMergeRegion(c.row, c.column, c.row + c.row_span - 1, c.column + c.column_span - 1)
            for c in table.cells
            if (c.row_span > 1 or c.column_span > 1) and (c.row, c.column) in values
        ],
    )


def _render_result(image: SemanticImage, title: str, strategy: str) -> str:
    if not image.ocr or image.ocr.status != "recognized":
        return ""
    mixed = any(isinstance(part, SemanticTable) for part in image.ocr.blocks)
    output = []
    for part in image.ocr.blocks:
        if isinstance(part, SemanticTable):
            grid = table_grid(part, {(c.row, c.column): c.plain_text() for c in part.cells})
            output.append(render_ocr_table(OcrTable((), tuple(tuple(row) for row in grid)), strategy))
        elif isinstance(part, SemanticParagraph):
            text = escape_ocr_text("".join(inline.value for inline in part.inlines if isinstance(inline, SemanticText)))
            if not mixed:
                lines = [f"> {title}"] if title else []
                lines.extend(f"> {line}" for line in text.splitlines())
                text = "\n".join(lines)
            output.append(text)
    return "\n\n".join(output)


def primary_blocks(block: SemanticBlock, title: str, strategy: str, progress: Any) -> list[str]:
    result = []
    for image, path in images(block):
        text = _render_result(image, title, strategy)
        if not text:
            continue
        if path:
            location = f"{' / '.join(path)} · OCR {image.occurrence}"
            text = f"**{location}**\n\n{text}"
            if len(path) > 1:
                progress.report_diagnostic(
                    "warning",
                    "Nested table OCR was placed after the outer table.",
                    code="OCR-NESTED-TABLE-LAYOUT",
                    location=location,
                )
        result.append(text)
    return result
