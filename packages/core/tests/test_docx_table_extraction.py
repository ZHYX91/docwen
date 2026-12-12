"""DOCX table projection through the shared semantic grid."""

from __future__ import annotations

import pytest
from docx import Document
from docx.document import Document as DocumentType
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docwen_core.docx_parsing.table_extraction import (
    MAX_DOCX_GRID_CELLS,
    DocxTableGeometryError,
    build_docx_table_semantic_grid,
    docx_table_layout,
    iter_docx_table_origin_cells,
    markdown_table_lines,
    render_docx_table_rows,
)

pytestmark = pytest.mark.contract


def test_origin_cell_walk_preserves_omitted_columns_and_horizontal_spans():
    document = Document()
    table = document.add_table(rows=2, cols=3)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "wide"
    table.cell(0, 2).text = "right"
    table.cell(1, 1).text = "middle"
    table.cell(1, 2).text = "last"
    row = table.rows[1]._tr
    row.remove(row.tc_lst[0])
    before = OxmlElement("w:gridBefore")
    before.set(qn("w:val"), "1")
    row.get_or_add_trPr().append(before)

    assert [(r, c, _plain_text(cell, r, c)) for r, c, cell in iter_docx_table_origin_cells(table._tbl)] == [
        (0, 0, "wide"),
        (0, 2, "right"),
        (1, 1, "middle"),
        (1, 2, "last"),
    ]


def test_origin_cell_walk_checks_cancellation_during_covered_rows():
    from tests.support.docx_tables import add_tall_vertical_merge

    table = add_tall_vertical_merge(Document(), rows=8)
    visited = 0

    def check():
        nonlocal visited
        visited += 1
        if visited == 3:
            raise RuntimeError("cancelled while crossing covered cells")

    cells = iter_docx_table_origin_cells(table._tbl, check_cancelled=check)
    assert next(cells)[:2] == (0, 0)
    with pytest.raises(RuntimeError, match="cancelled while crossing covered cells"):
        next(cells)
    assert visited == 3


def test_origin_cell_walk_rejects_orphan_vertical_continuation():
    document = Document()
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0)._tc.get_or_add_tcPr().append(OxmlElement("w:vMerge"))
    with pytest.raises(DocxTableGeometryError, match="orphan or mismatched"):
        list(iter_docx_table_origin_cells(table._tbl))


def _plain_text(cell, _row: int, _column: int) -> str:
    return "".join(node.text or "" for node in cell.iter(qn("w:t"))).replace("|", "\\|")


def test_horizontal_merge_runs_combine_grid_spans_before_vertical_resolution():
    table = Document().add_table(rows=2, cols=4)
    table.cell(0, 0).text = "wide"
    table.cell(1, 3).text = "last"
    for index, row in enumerate(table.rows):
        cells = row._tr.tc_lst
        row._tr.remove(cells[2])
        for column, cell in enumerate(cells[:2]):
            props = cell.get_or_add_tcPr()
            if column:
                span = OxmlElement("w:gridSpan")
                span.set(qn("w:val"), "2")
                props.append(span)
            for tag, restart in (("w:hMerge", column == 0), ("w:vMerge", index == 0)):
                merge = OxmlElement(tag)
                if restart:
                    merge.set(qn("w:val"), "restart")
                props.append(merge)

    layout = docx_table_layout(table._tbl)
    assert [(a.row, a.column, a.row_span, a.column_span) for a in layout.anchors] == [
        (0, 0, 2, 3),
        (0, 3, 1, 1),
        (1, 3, 1, 1),
    ]
    assert [(r, c) for r, c, _ in iter_docx_table_origin_cells(table._tbl)] == [(0, 0), (0, 3), (1, 3)]
    assert render_docx_table_rows(table._tbl, cell_text_resolver=_plain_text) == [
        ["wide", "wide", "wide", ""],
        ["wide", "wide", "wide", "last"],
    ]


@pytest.mark.parametrize("issue", ["orphan", "mismatch", "invalid", "drawing"])
def test_horizontal_merge_rejects_ambiguous_continuations_at_source(issue):
    table = Document().add_table(rows=1, cols=2)
    first, second = table.rows[0]._tr.tc_lst
    if issue != "orphan":
        restart = OxmlElement("w:hMerge")
        restart.set(qn("w:val"), "restart")
        first.get_or_add_tcPr().append(restart)
    continuation = OxmlElement("w:hMerge")
    second.get_or_add_tcPr().append(continuation)
    if issue == "mismatch":
        second.get_or_add_tcPr().append(OxmlElement("w:vMerge"))
    if issue == "invalid":
        continuation.set(qn("w:val"), "CONTINUE")
    if issue == "drawing":
        second.p_lst[0].add_r().append(OxmlElement("w:drawing"))
    for visit in (docx_table_layout, lambda table: list(iter_docx_table_origin_cells(table))):
        with pytest.raises(DocxTableGeometryError) as error:
            visit(table._tbl)
        assert error.value.code == "hmerge_invalid"
        assert "w:tc[2]" in error.value.location


def test_docx_table_markdown_preserves_rows_columns_and_escaped_pipes() -> None:
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "列|甲"
    table.cell(0, 1).text = "列乙"
    table.cell(1, 0).text = "值甲"
    table.cell(1, 1).text = "值乙"

    rendered = render_docx_table_rows(
        table._tbl,
        cell_text_resolver=_plain_text,
    )
    markdown = "\n".join(markdown_table_lines(rendered))

    assert markdown == "| 列\\|甲 | 列乙 |\n| --- | --- |\n| 值甲 | 值乙 |"


def test_shared_table_geometry_marks_a_horizontal_merge_once() -> None:
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "合并表头"
    table.cell(1, 0).text = "甲"
    table.cell(1, 1).text = "乙"

    rendered = render_docx_table_rows(
        table._tbl,
        cell_text_resolver=_plain_text,
        strategy="marker",
    )

    assert markdown_table_lines(rendered) == [
        "| 合并表头 | < |",
        "| --- | --- |",
        "| 甲 | 乙 |",
    ]


def test_structural_markdown_projection_places_delimiter_after_all_headers() -> None:
    rendered = [
        ["Region", "Sales", "<"],
        ["Quarter", "Q1", "Q2"],
        ["North", "10", "12"],
    ]

    assert markdown_table_lines(rendered, header_rows=2, header_columns=1) == [
        "| Region | Sales | < |",
        "| Quarter | Q1 | Q2 |",
        "| --- || --- | --- |",
        "| North | 10 | 12 |",
    ]


def test_structural_row_rendering_escapes_literal_merge_markers_only() -> None:
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "literal"
    table.cell(0, 1).text = "<"
    table.cell(1, 0).merge(table.cell(1, 1)).text = "merged"

    rendered = render_docx_table_rows(
        table._tbl,
        cell_text_resolver=_plain_text,
        strategy="marker",
        escape_literal_merge_markers=True,
    )

    assert rendered == [["literal", "\\<"], ["merged", "<"]]


def test_fill_row_rendering_escapes_repeated_literal_merge_markers() -> None:
    doc = Document()
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "^"

    rendered = render_docx_table_rows(
        table._tbl,
        cell_text_resolver=_plain_text,
        strategy="fill",
        escape_literal_merge_markers=True,
    )

    assert rendered == [["\\^", "\\^"]]


def test_shared_table_geometry_preserves_a_rectangular_horizontal_vertical_merge() -> None:
    document = Document()
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(1, 1)).text = "combined"

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert (grid[0][0].rowspan, grid[0][0].colspan, grid[0][0].anchor_text) == (2, 2, "combined")
    assert all(grid[row][column].anchor_text == "combined" for row in range(2) for column in range(2))


@pytest.mark.parametrize("wrapper", ["customXml", "sdt"])
@pytest.mark.parametrize("wrapped_kind", ["row", "cell"])
def test_shared_table_geometry_walks_only_legal_ordered_wrappers(wrapper: str, wrapped_kind: str) -> None:
    document = Document()
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "wrapped"
    if wrapped_kind == "row":
        _wrap_ooxml_child(table._tbl, table.rows[0]._tr, wrapper=wrapper)
    else:
        _wrap_ooxml_child(table.rows[0]._tr, table.cell(0, 0)._tc, wrapper=wrapper)

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert len(grid) == len(grid[0]) == 1
    assert grid[0][0].anchor_text == "wrapped"


def test_shared_table_geometry_does_not_collect_cells_from_a_nested_table() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=1)
    row = table.rows[0]._tr
    row.remove(table.cell(0, 0)._tc)
    wrapper = OxmlElement("w:customXml")
    nested_table = OxmlElement("w:tbl")
    nested_row = OxmlElement("w:tr")
    nested_row.append(OxmlElement("w:tc"))
    nested_table.append(nested_row)
    wrapper.append(nested_table)
    row.append(wrapper)

    with pytest.raises(DocxTableGeometryError) as rejected:
        build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert rejected.value.code == "cells_missing"


def test_shared_table_geometry_honors_leading_and_trailing_grid_offsets() -> None:
    document = Document()
    table = document.add_table(rows=3, cols=2)
    right_cell = table.cell(1, 1)
    left_cell = table.cell(2, 0)
    trailing_cell = table.cell(2, 1)._tc
    _remove_cell(table.rows[1]._tr, table.cell(1, 0)._tc)
    right_cell.text = "right"
    _set_row_grid_offset(table.rows[1]._tr, "gridBefore", "1")
    _remove_cell(table.rows[2]._tr, trailing_cell)
    left_cell.text = "left"
    _set_row_grid_offset(table.rows[2]._tr, "gridAfter", "1")

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert [cell.anchor_text for cell in grid[1]] == ["", "right"]
    assert [cell.anchor_text for cell in grid[2]] == ["left", ""]


def test_shared_table_geometry_matches_vertical_merge_after_grid_before() -> None:
    document = Document()
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 1).text = "vertical"
    _set_vertical_merge(table.cell(0, 1)._tc, "restart")
    continuation = table.cell(1, 1)._tc
    _remove_cell(table.rows[1]._tr, table.cell(1, 0)._tc)
    _set_row_grid_offset(table.rows[1]._tr, "gridBefore", "1")
    _set_vertical_merge(continuation, "continue")

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert (grid[0][1].rowspan, grid[0][1].anchor_text) == (2, "vertical")
    assert (grid[1][1].is_covered, grid[1][1].anchor_text) == (True, "vertical")


def test_shared_table_geometry_infers_an_omitted_table_grid() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "inferred"
    table._tbl.remove(table._tbl.tblGrid)

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert len(grid) == len(grid[0]) == 1
    assert grid[0][0].anchor_text == "inferred"


def test_shared_table_geometry_augments_a_short_table_grid_for_grid_span() -> None:
    document = Document()
    table = _table_with_grid_span(document, "2")
    table.cell(0, 0).text = "wide"

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert len(grid[0]) == 2
    assert (grid[0][0].colspan, grid[0][0].anchor_text) == (2, "wide")


def test_shared_table_geometry_applies_offset_against_an_augmented_grid() -> None:
    document = Document()
    table = document.add_table(rows=2, cols=1)
    table.cell(1, 0).text = "offset"
    grid_span = OxmlElement("w:gridSpan")
    grid_span.set(qn("w:val"), "3")
    table.cell(0, 0)._tc.get_or_add_tcPr().append(grid_span)
    _set_row_grid_offset(table.rows[1]._tr, "gridBefore", "2")

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert len(grid[0]) == 3
    assert [cell.anchor_text for cell in grid[1]] == ["", "", "offset"]


def test_shared_table_geometry_ignores_conflicting_grid_offsets() -> None:
    document = Document()
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "kept"
    _set_row_grid_offset(table.rows[0]._tr, "gridBefore", "2")
    _set_row_grid_offset(table.rows[0]._tr, "gridAfter", "1")

    grid = build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert len(grid[0]) == 1
    assert grid[0][0].anchor_text == "kept"


@pytest.mark.parametrize(
    ("prepare", "code"),
    [
        (lambda document: document.add_table(rows=0, cols=0), "rows_missing"),
        (lambda document: _table_row_without_cells(document), "cells_missing"),
        (lambda document: _table_with_grid_span(document, "not-an-integer"), "grid_span_invalid"),
        (lambda document: _table_with_grid_span(document, "0"), "grid_span_invalid"),
        (lambda document: _table_with_grid_span(document, "-1"), "grid_span_invalid"),
        (lambda document: _table_with_grid_span(document, None), "grid_span_invalid"),
        (lambda document: _table_with_vertical_merge(document, "orphan"), "vmerge_invalid"),
        (lambda document: _table_with_vertical_merge(document, "mismatched"), "vmerge_invalid"),
        (lambda document: _table_with_vertical_merge(document, "invalid_enum"), "vmerge_invalid"),
        (lambda document: _table_with_vertical_merge(document, "uppercase"), "vmerge_invalid"),
        (lambda document: _table_with_grid_offset(document, "gridBefore", None), "grid_offset_invalid"),
        (lambda document: _table_with_grid_offset(document, "gridAfter", "-1"), "grid_offset_invalid"),
        (lambda document: _table_with_grid_offset(document, "gridBefore", "not-an-integer"), "grid_offset_invalid"),
    ],
)
def test_shared_table_geometry_rejects_malformed_ooxml(prepare, code: str) -> None:
    document = Document()
    table = prepare(document)

    with pytest.raises(DocxTableGeometryError) as rejected:
        build_docx_table_semantic_grid(table._tbl, cell_text_resolver=_plain_text)

    assert rejected.value.code == code


def _table_row_without_cells(document: DocumentType):
    table = document.add_table(rows=1, cols=1)
    row = table.rows[0]._tr
    row.remove(table.cell(0, 0)._tc)
    return table


def _table_with_grid_span(document: DocumentType, value: str | None):
    table = document.add_table(rows=1, cols=1)
    grid_span = OxmlElement("w:gridSpan")
    if value is not None:
        grid_span.set(qn("w:val"), value)
    table.cell(0, 0)._tc.get_or_add_tcPr().append(grid_span)
    return table


def _wrap_ooxml_child(parent, child, *, wrapper: str) -> None:
    index = parent.index(child)
    parent.remove(child)
    container = OxmlElement(f"w:{wrapper}")
    if wrapper == "sdt":
        content = OxmlElement("w:sdtContent")
        content.append(child)
        container.append(content)
    else:
        container.append(child)
    parent.insert(index, container)


def _remove_cell(row, cell) -> None:
    row.remove(cell)


def _set_vertical_merge(cell, value: str | None) -> None:
    vertical_merge = OxmlElement("w:vMerge")
    if value is not None:
        vertical_merge.set(qn("w:val"), value)
    cell.get_or_add_tcPr().append(vertical_merge)


def _set_row_grid_offset(row, name: str, value: str | None) -> None:
    offset = OxmlElement(f"w:{name}")
    if value is not None:
        offset.set(qn("w:val"), value)
    row.get_or_add_trPr().append(offset)


def _table_with_vertical_merge(document: DocumentType, malformation: str):
    if malformation == "mismatched":
        table = document.add_table(rows=2, cols=2)
        first_row = table.rows[0]._tr
        anchor = table.cell(0, 0)._tc
        _remove_cell(first_row, table.cell(0, 1)._tc)
        grid_span = OxmlElement("w:gridSpan")
        grid_span.set(qn("w:val"), "2")
        anchor.get_or_add_tcPr().append(grid_span)
        _set_vertical_merge(anchor, "restart")
        _set_vertical_merge(table.cell(1, 0)._tc, "continue")
        return table
    table = document.add_table(rows=1, cols=1)
    _set_vertical_merge(
        table.cell(0, 0)._tc,
        {"invalid_enum": "bogus", "uppercase": "RESTART"}.get(malformation),
    )
    return table


def _table_with_grid_offset(document: DocumentType, name: str, value: str | None):
    table = document.add_table(rows=1, cols=1)
    _set_row_grid_offset(table.rows[0]._tr, name, value)
    return table


def test_structural_markdown_projection_preserves_zero_header_rows() -> None:
    rendered = [["Alice", "10"], ["Bob", "20"]]

    assert markdown_table_lines(rendered, header_rows=0) == [
        "| --- | --- |",
        "| Alice | 10 |",
        "| Bob | 20 |",
    ]


def test_structural_markdown_projection_allows_row_headers_without_column_headers() -> None:
    rendered = [["North", "10"], ["South", "8"]]

    assert markdown_table_lines(rendered, header_rows=0, header_columns=1) == [
        "| --- || --- |",
        "| North | 10 |",
        "| South | 8 |",
    ]


def test_large_span_keeps_one_sparse_anchor_but_rejects_dense_projection_before_read() -> None:
    table = _table_with_grid_span(Document(), str(MAX_DOCX_GRID_CELLS + 1))
    layout = docx_table_layout(table._tbl)
    assert (layout.row_count, layout.column_count) == (1, MAX_DOCX_GRID_CELLS + 1)
    assert len(layout.anchors) == 1 and layout.anchors[0].column_span == layout.column_count
    with pytest.raises(DocxTableGeometryError) as rejected:
        build_docx_table_semantic_grid(
            table._tbl, cell_text_resolver=lambda *_: pytest.fail("read contents before validating geometry")
        )
    assert rejected.value.code == "grid_budget_exceeded"


def test_sparse_layout_does_not_invent_contents_for_omitted_grid_intervals() -> None:
    table = Document().add_table(rows=1, cols=1)
    table._tbl.remove(table._tbl.tblGrid)
    _set_row_grid_offset(table.rows[0]._tr, "gridBefore", "3")
    _set_row_grid_offset(table.rows[0]._tr, "gridAfter", "13")
    layout = docx_table_layout(table._tbl)
    assert [(a.column, a.column_span, a.element is None) for a in layout.anchors] == [
        (0, 3, True),
        (3, 1, False),
        (4, 13, True),
    ]

    assert [(a.column, a.column_span) for a in layout.anchors_for_headers(2)] == [(0, 2), (2, 1), (3, 1), (4, 13)]


@pytest.mark.parametrize("kind", ["row", "cell"])
@pytest.mark.parametrize("preferred", [True, False])
def test_table_alternate_preserves_header_and_cell_coordinates(kind, preferred):
    from copy import deepcopy
    from io import BytesIO

    from lxml import etree

    from docwen_core.docx_parsing.document_semantics import extract_semantic_table_metadata
    from docwen_core.docx_parsing.xml_ns import NS_MC

    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    for row in range(2):
        for column in range(2):
            table.cell(row, column).text = f"{row}{column}"
    header = table.rows[0]._tr
    first = table.cell(0, 0)._tc
    header.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    mark = OxmlElement("w:cnfStyle")
    mark.set(qn("w:firstColumn"), "1")
    first.get_or_add_tcPr().append(mark)
    item = header if kind == "row" else first
    alternate = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC, "other": "urn:unsupported"})
    item.addprevious(alternate)
    choice = etree.SubElement(alternate, f"{{{NS_MC}}}Choice", Requires="w14" if preferred else "other")
    fallback = etree.SubElement(alternate, f"{{{NS_MC}}}Fallback")
    selected, rejected = (choice, fallback) if preferred else (fallback, choice)
    wrapper = etree.SubElement(selected, qn("w:sdt"))
    etree.SubElement(wrapper, qn("w:sdtContent")).append(item)
    extra = deepcopy(item)
    next(extra.iter(qn("w:t"))).text = "discarded"
    for flag in list(extra.iter(qn("w:cnfStyle"), qn("w:tblHeader"))):
        parent = flag.getparent()
        assert parent is not None
        parent.remove(flag)
    rejected.append(extra)
    buffer = BytesIO()
    doc.save(buffer)
    native = Document(buffer).tables[0]._tbl
    layout = docx_table_layout(native)
    assert (layout.row_count, layout.column_count) == (2, 2)
    cells = list(iter_docx_table_origin_cells(native))
    assert [(r, c, _plain_text(cell, r, c)) for r, c, cell in cells] == [
        (0, 0, "00"),
        (0, 1, "01"),
        (1, 0, "10"),
        (1, 1, "11"),
    ]
    assert [a.element for a in layout.anchors] == [cell for _, _, cell in cells]
    metadata = extract_semantic_table_metadata(native, default_first_row=False)
    assert (metadata.header_rows, metadata.header_columns, metadata.repeat_header) == (1, 1, "always")


@pytest.mark.parametrize("kind", ["row", "cell"])
def test_table_property_only_alternatives_do_not_add_grid_positions(kind):
    from lxml import etree

    from docwen_core.docx_parsing.xml_ns import NS_MC

    table = Document().add_table(rows=1, cols=1)
    parent = table._tbl if kind == "row" else table.rows[0]._tr
    alt = etree.SubElement(parent, f"{{{NS_MC}}}AlternateContent")
    choice = etree.SubElement(alt, f"{{{NS_MC}}}Choice", Requires="w14")
    etree.SubElement(choice, qn("w:trPr" if kind == "row" else "w:tcPr"))
    etree.SubElement(alt, f"{{{NS_MC}}}Fallback")
    layout = docx_table_layout(table._tbl)
    assert (layout.row_count, layout.column_count, len(layout.anchors)) == (1, 1, 1)


def test_unavailable_nested_table_branch_uses_complete_outer_fallback():
    from lxml import etree

    from docwen_core.docx_parsing.xml_ns import NS_MC

    table = Document().add_table(rows=1, cols=1)
    row = table.rows[0]._tr
    alt = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"other": "urn:unsupported"})
    row.addprevious(alt)
    choice = etree.SubElement(alt, f"{{{NS_MC}}}Choice", Requires="w14")
    nested = etree.SubElement(choice, f"{{{NS_MC}}}AlternateContent")
    etree.SubElement(nested, f"{{{NS_MC}}}Choice", Requires="other").append(OxmlElement("w:tr"))
    etree.SubElement(alt, f"{{{NS_MC}}}Fallback").append(row)
    layout = docx_table_layout(table._tbl)
    assert (layout.row_count, layout.column_count) == (1, 1)
    assert layout.anchors[0].element is row.tc_lst[0]
