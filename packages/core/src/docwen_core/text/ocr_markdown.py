"""Write OCR literals and model-validated grids without parsing recognized syntax."""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

from docwen_core.export_semantics import render_table_semantic_grid
from docwen_core.text.ocr import OcrTextRegion

if TYPE_CHECKING:
    from docwen_core.text.table_recognition import OcrTable

# Entities are decoded as text tokens. They cannot become delimiters even
# when the reader supports Wiki embeds, bare URLs, math or footnotes.
_ENTITIES = {"&": "&amp;", "<": "&lt;", ">": "&gt;", "|": r"\|"}
_SYNTAX = re.compile(
    r"[\\\[\]*_\x60~$^#@{}&<>|]|^[-+= \t]|(?<=\d)[.)](?=\s|$)|:(?=\S)|(?<=[a-zA-Z0-9])\.(?=[a-zA-Z])|=(?==)|%(?=%)"
)


def _literal(match: re.Match[str]) -> str:
    return _ENTITIES.get(match[0], f"&#{ord(match[0])};")


def escape_ocr_text(text: str) -> str:
    """Escape each logical line independently, keeping line breaks for the caller."""
    return "\n".join(_SYNTAX.sub(_literal, line) for line in text.splitlines())


def render_ocr_table(table: OcrTable, strategy: str) -> str:
    grid = [list(row) for row in table.grid]
    values = render_table_semantic_grid(grid, strategy=strategy)
    lines = []
    for cells, row in zip(grid, values, strict=True):
        fields = [
            value if cell.is_covered and strategy == "marker" else escape_ocr_text(value).replace("\n", "<br>")
            for cell, value in zip(cells, row, strict=True)
        ]
        lines.append("| " + " | ".join(fields) + " |")
    lines.insert(1, "| " + " | ".join("---" for _ in grid[0]) + " |")
    return "\n".join(lines)


def render_ocr_blocks(blocks: tuple[OcrTextRegion | OcrTable, ...], strategy: str) -> str:
    return "\n\n".join(
        escape_ocr_text(block.text) if isinstance(block, OcrTextRegion) else render_ocr_table(block, strategy)
        for block in blocks
    )
