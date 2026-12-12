"""Business-neutral OOXML table geometry and Markdown projection."""

from __future__ import annotations

from collections.abc import Callable, Iterator
from dataclasses import dataclass, replace
from typing import TYPE_CHECKING, Any

from docwen_core.docx_parsing.compatibility import ALTERNATE_CONTENT, compatible_branches

if TYPE_CHECKING:
    from docwen_core.export_semantics import TableSemanticCell


DocxCellTextResolver = Callable[[Any, int, int], str]


class DocxTableGeometryError(ValueError):
    """One deterministic malformed-geometry failure from a DOCX table."""

    def __init__(self, code: str, message: str, *, location: str = "") -> None:
        super().__init__(message)
        self.code = code
        self.location = location


def iter_docx_table_origin_cells(
    tbl_element: Any,
    *,
    check_cancelled: Callable[[], None] | None = None,
) -> Iterator[tuple[int, int, Any]]:
    """Visit each authored cell once, without resolving covered grid positions.

    python-docx's ``row.cells`` recursively follows every vertical continuation
    back to its origin. Repeating that lookup for every row is unnecessary for
    content/role visitors and exceeds the Python stack for a tall merged cell.
    Keep only the preceding row's active spans while walking physical cells in
    document order. Coordinates include omitted leading grid columns.
    """
    active_spans: dict[int, int] = {}
    for row_index, row in enumerate(logical_table_rows(tbl_element)):
        column, _after = _row_grid_offsets(row)
        next_spans: dict[int, int] = {}
        for cell, span, merge in _row_anchors(row, check_cancelled):
            if merge == "continue":
                if active_spans.get(column) != span:
                    raise DocxTableGeometryError(
                        "vmerge_invalid",
                        f"DOCX table row {row_index} has an orphan or mismatched vertical merge continuation.",
                    )
                next_spans[column] = span
            else:
                if merge == "restart":
                    next_spans[column] = span
                yield row_index, column, cell
            column += span
        active_spans = next_spans


# Only for consumers that must materialize every position (including covered
# positions). Use the same projected area as other dense Office grids. Sparse
# semantic import below has no logical-area allocation or truncation.
MAX_DOCX_GRID_CELLS = 1_000_000


@dataclass(frozen=True, slots=True)
class DocxTableAnchor:
    row: int
    column: int
    row_span: int
    column_span: int
    element: Any | None  # None represents an omitted leading/trailing interval.


@dataclass(frozen=True, slots=True)
class DocxTableLayout:
    row_count: int
    column_count: int
    anchors: tuple[DocxTableAnchor, ...]

    def anchors_for_headers(self, header_columns: int) -> Iterator[DocxTableAnchor]:
        """Split omitted intervals at a role change. Never split an authored merge."""
        for anchor in self.anchors:
            right = anchor.column + anchor.column_span
            if anchor.element is None and anchor.column < header_columns < right:
                yield replace(anchor, column_span=header_columns - anchor.column)
                yield replace(anchor, column=header_columns, column_span=right - header_columns)
            else:
                yield anchor


def docx_table_layout(tbl_element: Any, *, check_cancelled: Callable[[], None] | None = None) -> DocxTableLayout:
    """Resolve wrappers, offsets and vertical continuations before reading contents."""
    from docx.oxml.ns import qn

    rows = logical_table_rows(tbl_element)
    if not rows:
        raise DocxTableGeometryError("rows_missing", "DOCX table has no rows.")

    table_grid = tbl_element.find(qn("w:tblGrid"))
    declared_grid_width = len(table_grid.findall(qn("w:gridCol"))) if table_grid is not None else 0
    row_layouts: list[list[tuple[Any, int, str | None]]] = []
    widths: list[tuple[int, int, int]] = []
    for row_index, row in enumerate(rows):
        if check_cancelled is not None:
            check_cancelled()
        cells = list(_row_anchors(row, check_cancelled))
        if not cells:
            raise DocxTableGeometryError(
                "cells_missing",
                f"DOCX table row {row_index} has no cells.",
            )
        grid_before, grid_after = _row_grid_offsets(row)
        row_layouts.append(cells)
        widths.append((grid_before, sum(span for _, span, _ in cells), grid_after))

    if declared_grid_width > 0:
        # As a short grid expands, previously conflicting offsets can become
        # admissible. Resolve each offset once in increasing order.
        grid_width = max(declared_grid_width, max(width for _, width, _ in widths))
        for before, width, _ in sorted(widths):
            if before > grid_width:
                break
            grid_width = max(grid_width, before + width)
        effective_grid_befores = [before if before <= grid_width else 0 for before, _, _ in widths]
    else:
        effective_grid_befores = [before for before, _, _ in widths]
        grid_width = max(before + width + after for before, width, after in widths)

    anchors: list[DocxTableAnchor] = []
    active: dict[int, int] = {}
    for row_index, (cells, column) in enumerate(zip(row_layouts, effective_grid_befores, strict=True)):
        pending: dict[int, int] = {}
        if column:
            anchors.append(DocxTableAnchor(row_index, 0, 1, column, None))
        for cell, span, merge in cells:
            if check_cancelled is not None:
                check_cancelled()
            if merge == "continue":
                index = active.get(column)
                if index is None or anchors[index].column_span != span:
                    raise DocxTableGeometryError(
                        "vmerge_invalid",
                        f"DOCX table row {row_index} has an orphan or mismatched vertical merge continuation.",
                    )
                origin = anchors[index]
                anchors[index] = replace(origin, row_span=origin.row_span + 1)
                pending[column] = index
            else:
                if merge == "restart":
                    pending[column] = len(anchors)
                anchors.append(DocxTableAnchor(row_index, column, 1, span, cell))
            column += span
        if column < grid_width:
            anchors.append(DocxTableAnchor(row_index, column, 1, grid_width - column, None))
        active = pending
    return DocxTableLayout(len(rows), grid_width, tuple(anchors))


def build_docx_table_semantic_grid(
    tbl_element: Any, *, cell_text_resolver: DocxCellTextResolver
) -> list[list[TableSemanticCell]]:
    """Materialize a bounded grid only for consumers requiring dense projection."""
    from docwen_core.export_semantics import TableMergeRegion, build_table_semantic_grid

    layout = docx_table_layout(tbl_element)
    if layout.row_count * layout.column_count > MAX_DOCX_GRID_CELLS:
        raise DocxTableGeometryError(
            "grid_budget_exceeded", f"Dense DOCX table projection exceeds {MAX_DOCX_GRID_CELLS} grid positions."
        )
    texts: dict[tuple[int, int], str] = {}
    regions: list[TableMergeRegion] = []
    for cell in layout.anchors:
        if cell.element is None:
            continue
        texts[cell.row, cell.column] = cell_text_resolver(cell.element, cell.row, cell.column)
        if cell.row_span > 1 or cell.column_span > 1:
            regions.append(
                TableMergeRegion(
                    start_row=cell.row,
                    start_col=cell.column,
                    end_row=cell.row + cell.row_span - 1,
                    end_col=cell.column + cell.column_span - 1,
                )
            )
    return build_table_semantic_grid(
        row_count=layout.row_count,
        col_count=layout.column_count,
        cell_text_by_position=texts,
        merge_regions=regions,
        max_cells=MAX_DOCX_GRID_CELLS,
    )


def render_docx_table_rows(
    tbl_element: Any,
    *,
    cell_text_resolver: DocxCellTextResolver,
    strategy: str = "fill",
    escape_literal_merge_markers: bool = False,
) -> list[list[str]]:
    """Render an OOXML table through the shared semantic-grid policy."""

    from docwen_core.export_semantics import render_table_semantic_grid

    grid = build_docx_table_semantic_grid(
        tbl_element,
        cell_text_resolver=cell_text_resolver,
    )
    if not grid:
        return []
    rendered = render_table_semantic_grid(grid, strategy=strategy)
    if not escape_literal_merge_markers:
        return rendered
    return [
        [
            (f"\\{value}" if value in {"<", "^"} and (strategy != "marker" or not cell.is_covered) else value)
            for cell, value in zip(row_cells, rendered_row, strict=True)
        ]
        for row_cells, rendered_row in zip(grid, rendered, strict=True)
    ]


def markdown_table_lines(
    rendered: list[list[str]],
    *,
    header_rows: int = 1,
    header_columns: int = 0,
) -> list[str]:
    """Project rendered semantic rows into a Markdown table."""

    if not rendered or not any(any(cell for cell in row) for row in rendered):
        return []
    width = len(rendered[0])
    bounded_header_rows = max(0, min(header_rows, len(rendered)))
    bounded_header_columns = max(0, min(header_columns, width))
    lines: list[str] = []
    for row_index, row in enumerate(rendered):
        if row_index == bounded_header_rows:
            delimiters = ["---"] * width
            if 0 < bounded_header_columns < width:
                line = (
                    "| "
                    + " | ".join(delimiters[:bounded_header_columns])
                    + " || "
                    + " | ".join(delimiters[bounded_header_columns:])
                    + " |"
                )
            else:
                line = "| " + " | ".join(delimiters) + " |"
            lines.append(line)
        padded = [*row, *([""] * (width - len(row)))]
        lines.append("| " + " | ".join(padded[:width]) + " |")
    if bounded_header_rows == len(rendered):
        delimiters = ["---"] * width
        if 0 < bounded_header_columns < width:
            lines.append(
                "| "
                + " | ".join(delimiters[:bounded_header_columns])
                + " || "
                + " | ".join(delimiters[bounded_header_columns:])
                + " |"
            )
        else:
            lines.append("| " + " | ".join(delimiters) + " |")
    return lines


def logical_table_rows(table: Any) -> list[Any]:
    from docx.oxml.ns import qn

    return _logical_children(table, target_tag=qn("w:tr"))


def logical_row_cells(row: Any) -> list[Any]:
    from docx.oxml.ns import qn

    return _logical_children(row, target_tag=qn("w:tc"))


def _alternate_children(element: Any, target_tag: str) -> list[Any]:
    """Never silently compact coordinates when no representation can supply the grid."""
    from docx.oxml.ns import qn

    nested_loss = None
    for branch in compatible_branches(element):
        try:
            selected = _logical_children(branch, target_tag=target_tag)
        except DocxTableGeometryError as exc:
            if exc.code != "alternate_unsupported":
                raise
            # A nested unsupported branch disqualifies this representation,
            # but a complete outer Fallback can still supply the geometry.
            nested_loss = exc
            continue
        if selected:
            return selected
    if nested_loss is not None:
        raise nested_loss
    # Property alternatives are legal siblings of physical rows/cells and
    # require no placeholders. Unknown structural content has no provable span.
    properties = {qn(name) for name in ("w:tblPr", "w:tblPrEx", "w:trPr", "w:tcPr", "w:tblGrid")}
    if all(child.tag in properties for branch in element for child in branch):
        return []
    path = element.getroottree().getpath(element)
    kind = "rows" if target_tag == qn("w:tr") else "cells"
    raise DocxTableGeometryError(
        "alternate_unsupported",
        f"No supported representation for DOCX table {kind} at {path}.",
        location=path,
    )


def _logical_children(parent: Any, *, target_tag: str) -> list[Any]:
    """Return ordered logical rows or cells through only legal OOXML wrappers."""

    from docx.oxml.ns import qn

    custom_xml_tag = qn("w:customXml")
    sdt_tag = qn("w:sdt")
    sdt_content_tag = qn("w:sdtContent")
    pending = list(reversed(list(parent)))
    logical_children: list[Any] = []
    while pending:
        child = pending.pop()
        if child.tag == target_tag:
            logical_children.append(child)
        elif child.tag == ALTERNATE_CONTENT:
            logical_children.extend(_alternate_children(child, target_tag))
        elif child.tag == custom_xml_tag:
            pending.extend(reversed(list(child)))
        elif child.tag == sdt_tag:
            contents = [item for item in child if item.tag == sdt_content_tag]
            for content in reversed(contents):
                pending.extend(reversed(list(content)))
    return logical_children


def _row_grid_offsets(row: Any) -> tuple[int, int]:
    """Return validated leading/trailing row grid offsets."""

    from docx.oxml.ns import qn

    tr_pr = row.find(qn("w:trPr"))
    if tr_pr is None:
        return 0, 0
    grid_before_element = tr_pr.find(qn("w:gridBefore"))
    grid_after_element = tr_pr.find(qn("w:gridAfter"))
    grid_before = _grid_offset(grid_before_element, name="gridBefore")
    grid_after = _grid_offset(grid_after_element, name="gridAfter")
    return grid_before, grid_after


def _grid_offset(element: Any, *, name: str) -> int:
    """Return one non-negative explicit OOXML row grid offset."""

    from docx.oxml.ns import qn

    if element is None:
        return 0
    raw_value = element.get(qn("w:val"))
    try:
        offset = int(raw_value)
    except (TypeError, ValueError) as exc:
        raise DocxTableGeometryError(
            "grid_offset_invalid",
            f"DOCX table {name} must be a non-negative integer.",
        ) from exc
    if offset < 0:
        raise DocxTableGeometryError(
            "grid_offset_invalid",
            f"DOCX table {name} must be a non-negative integer.",
        )
    return offset


def _row_anchors(row: Any, check_cancelled: Callable[[], None] | None) -> Iterator[tuple[Any, int, str | None]]:
    """Fold legacy hMerge runs into grid spans before validating vertical merges."""
    from docx.oxml.ns import qn

    pending: tuple[Any, int, str | None] | None = None
    for cell in logical_row_cells(row):
        if check_cancelled is not None:
            check_cancelled()
        properties = cell.find(qn("w:tcPr"))
        span = _grid_span(properties)
        vertical = _merge_state(properties, "vMerge")
        horizontal = _merge_state(properties, "hMerge")
        if horizontal == "continue":
            if pending is None or pending[2] != vertical or not _empty_continuation(cell):
                path = cell.getroottree().getpath(cell)
                raise DocxTableGeometryError(
                    "hmerge_invalid",
                    f"Orphan, mismatched or nonempty DOCX horizontal merge continuation at {path}.",
                    location=path,
                )
            pending = (pending[0], pending[1] + span, vertical)
            continue
        if pending is not None:
            yield pending
            pending = None
        if horizontal == "restart":
            pending = (cell, span, vertical)
        else:
            yield cell, span, vertical
    if pending is not None:
        yield pending


def _empty_continuation(cell: Any) -> bool:
    """Discard only formatting and empty paragraphs, never authored content or resources."""
    from docx.oxml.ns import qn

    pending = list(cell)
    while pending:
        node = pending.pop()
        if node.tag in {qn("w:tcPr"), qn("w:pPr"), qn("w:rPr")}:
            continue
        if node.tag in {qn("w:p"), qn("w:r")}:
            pending.extend(node)
        elif node.tag != qn("w:t") or node.text:
            return False
    return True


def _merge_state(tc_pr: Any, name: str) -> str | None:
    """Return one strict OOXML merge state."""

    from docx.oxml.ns import qn

    if tc_pr is None:
        return None
    merge = tc_pr.find(qn(f"w:{name}"))
    if merge is None:
        return None
    raw_value = merge.get(qn("w:val"))
    if raw_value is None:
        return "continue"
    if raw_value not in {"continue", "restart"}:
        path = merge.getroottree().getpath(merge)
        raise DocxTableGeometryError(
            f"{name.lower()}_invalid",
            f"DOCX table {name} must be continue, restart, or omitted at {path}.",
            location=path,
        )
    return raw_value


def _grid_span(tc_pr: Any) -> int:
    """Return one positive OOXML grid span or a stable geometry error."""

    from docx.oxml.ns import qn

    if tc_pr is None:
        return 1
    grid_span = tc_pr.find(qn("w:gridSpan"))
    if grid_span is None:
        return 1
    raw_value = grid_span.get(qn("w:val"))
    try:
        span = int(raw_value)
    except (TypeError, ValueError) as exc:
        raise DocxTableGeometryError(
            "grid_span_invalid",
            "DOCX table gridSpan must be a positive integer.",
        ) from exc
    if span <= 0:
        raise DocxTableGeometryError(
            "grid_span_invalid",
            "DOCX table gridSpan must be a positive integer.",
        )
    return span
