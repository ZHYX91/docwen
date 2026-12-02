"""Small native-OOXML table fixtures shared by content visitors."""

from __future__ import annotations

from copy import deepcopy
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from docx.document import Document
    from docx.table import Table


def add_tall_vertical_merge(document: Document, *, rows: int = 1024, text: str = "Merged １") -> Table:
    """Extend a python-docx-created vertical merge with identical continuation rows."""
    if rows < 2:
        raise ValueError("A vertical merge needs at least two rows")
    table = document.add_table(rows=2, cols=1)
    table.cell(0, 0).merge(table.cell(1, 0)).text = text
    continuation = table._tbl.tr_lst[1]
    for _ in range(rows - 2):
        table._tbl.append(deepcopy(continuation))
    return table
