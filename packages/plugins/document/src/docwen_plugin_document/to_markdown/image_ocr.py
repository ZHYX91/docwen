"""DOCX image OCR state scoped to one conversion."""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any

from docx.oxml.ns import qn

from docwen_core.docx_parsing.table_extraction import iter_docx_table_origin_cells
from docwen_core.text.ocr import OcrOutcome
from docwen_core.text.table_recognition import TableRecognitionOutcome


class ImageOcrState:
    """A request fixes the RapidOCR slot, pinned table models and preprocessing."""

    def __init__(self) -> None:
        self.results: dict[tuple[bytes, str, str, str, bool], tuple[OcrOutcome, TableRecognitionOutcome]] = {}
        self._tables: dict[Any, dict[Any, str]] = {}

    @staticmethod
    def key(
        path: str, source_format: str, language: str, locale: str, tables: bool
    ) -> tuple[bytes, str, str, str, bool]:
        with Path(path).open("rb") as stream:
            digest = hashlib.file_digest(stream, "sha256").digest()
        return digest, source_format, language, locale, tables

    def cell_path(self, source: Any) -> str:
        if source is None:
            return ""
        labels = []
        for cell in source.iterancestors(qn("w:tc")):
            table = next(cell.iterancestors(qn("w:tbl")), None)
            if table is None:
                continue
            if table not in self._tables:
                self._tables[table] = {
                    item: f"R{row + 1}C{column + 1}" for row, column, item in iter_docx_table_origin_cells(table)
                }
            if cell in self._tables[table]:
                labels.append(self._tables[table][cell])
        return " / ".join(reversed(labels))
