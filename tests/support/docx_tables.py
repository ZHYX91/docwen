"""Small native-OOXML table fixtures shared by content visitors."""

from __future__ import annotations

from copy import deepcopy
from typing import TYPE_CHECKING, Literal

if TYPE_CHECKING:
    from docx.document import Document
    from docx.table import Table


def add_header_boundary_table(
    document: Document, hint: Literal["style", "repeat", "default", "column_conflict", "column", "verified"]
) -> Table:
    """Place independent header hints around a vertical merge and an optional horizontal merge."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    def mark(properties, flag):
        style = OxmlElement("w:cnfStyle")
        style.set(qn(f"w:{flag}"), "1")
        style.set(qn("w:val"), "100000000000" if flag == "firstRow" else "001000000000")
        properties.append(style)

    table = document.add_table(rows=3, cols=2)
    table.cell(0, 0).merge(table.cell(1, 0)).text = "Area"
    for row, name in enumerate(("North", "South", "East")):
        table.cell(row, 1).text = name
    if hint in {"style", "verified"}:
        mark(table.rows[0]._tr.get_or_add_trPr(), "firstRow")
    if hint in {"repeat", "column_conflict"}:
        for header in table.rows[: (2 if hint == "column_conflict" else 1)]:
            header._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    if hint in {"column", "column_conflict", "verified"}:
        mark(table.cell(0, 0)._tc.get_or_add_tcPr(), "firstColumn")
    if hint == "column_conflict":
        table.cell(2, 0).merge(table.cell(2, 1)).text = "East"
    return table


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
