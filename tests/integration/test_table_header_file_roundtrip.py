"""Direct Markdown/DOCX files keep roles separate from style and pagination."""

from __future__ import annotations

from functools import cache
from pathlib import Path
from typing import Any
from zipfile import ZipFile

import lxml.etree as etree
import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest
from docwen_core.models.semantic_document import SemanticTable, derive_table_header_shape
from docwen_plugin_document.to_markdown.converter import DocxToMarkdownConverter
from docwen_plugin_markdown.document_semantics import analyze_document_semantics, annotate_table_semantics
from docwen_plugin_markdown.mistune_extensions import parse_markdown_text
from docwen_plugin_markdown.renderer_inlines import extract_text_content
from docwen_plugin_markdown.to_docx.content import freeze_markdown
from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter
from docwen_runtime.config.document_styles import build_document_style_catalog
from tests.support.cancellation import FakeCancellationTokenView
from tests.support.config import FakeConfigView
from tests.support.docx_tables import add_header_boundary_table
from tests.support.execution import FakeExecutionContext
from tests.support.logging import FakePluginLogger
from tests.support.progress import FakeProgressSink
from tests.support.workspace import FakeWorkspaceHandle

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]

_SOURCE = """| Region | Sales | < |
| Quarter | Q1 | Q2 |
| --- || --- | --- |
| North | 10 | 12 |
| ^ | 8 | 11 |
"""


@cache
def _style_catalog():
    return build_document_style_catalog(
        {"gui": {"language": {"locale": "en_US"}}},
        locales_dir=Path(__file__).resolve().parents[2] / "i18n" / "locales",
    )


def _context(path: Path, staging: Path, *, target: str, structural: bool = True) -> FakeExecutionContext:
    staging.mkdir()
    request = ConversionRequest(
        request_id=f"table-{target}",
        input_refs=[FileRef(path=str(path), format="markdown" if target == "docx" else "docx", category="document")],
        target_format=target,
        options={
            "locale": "en_US",
            "heading_merge_mode": "never",
            "markdown_extensions": {
                "input": {"structural_tables": structural},
                "output": {"structural_tables": structural},
            },
        },
    )
    return FakeExecutionContext(
        request,
        FakeWorkspaceHandle(str(path), str(staging)),
        FakeConfigView(),
        FakeProgressSink(),
        FakeCancellationTokenView(),
        FakePluginLogger(),
        document_style_catalog=_style_catalog(),
    )


def _export(tmp_path: Path, source: str) -> Path:
    path = tmp_path / "source.md"
    path.write_text(source, encoding="utf-8")
    result = MdToDocxConverter().convert(_context(path, tmp_path / "docx-output", target="docx"))
    assert result.success, result.error
    # Reverse conversion must depend only on the isolated DOCX, not its source.
    path.unlink()
    return Path(result.artifacts[0].staging_path)


def _import(tmp_path: Path, path: Path, *, structural: bool = True):
    result = DocxToMarkdownConverter().convert(
        _context(path, tmp_path / "md-output", target="md", structural=structural)
    )
    return result, Path(result.artifacts[0].staging_path).read_text(encoding="utf-8") if result.success else ""


def _read_structural_table(markdown: str) -> SemanticTable:
    ast = parse_markdown_text(markdown, extensions=MarkdownExtensions(structural_tables=True))
    nodes, diagnostics = annotate_table_semantics(ast)
    assert not diagnostics
    [recovered] = [block for block in freeze_markdown(nodes).document.blocks if isinstance(block, SemanticTable)]
    return recovered


@pytest.mark.parametrize(
    "hint, expected",
    [("style", (0, 0)), ("repeat", (0, 0)), ("default", (0, 0)), ("column_conflict", (2, 0)), ("column", (0, 1))],
)
def test_native_header_boundaries_survive_structural_markdown_readback(tmp_path, hint, expected):
    doc = Document()
    add_header_boundary_table(doc, hint)
    path = tmp_path / "boundary.docx"
    doc.save(str(path))
    result, markdown = _import(tmp_path, path)
    assert result.success, result.error
    recovered = _read_structural_table(markdown)
    assert derive_table_header_shape(recovered) == expected
    assert recovered.anchor_at(0, 0).row_span == 2
    if hint == "column_conflict":
        assert recovered.repeat_header == "always"
        assert recovered.anchor_at(2, 0).column_span == 2
    else:
        assert recovered.repeat_header == "inherit"


@pytest.mark.parametrize("omitted, merged", [(2, False), (3, False), (2, True), (4, True)])
def test_sparse_docx_intervals_become_independent_empty_cells(tmp_path, omitted, merged):
    doc = Document()
    width = 2 * omitted + 2 if merged else omitted + 2
    row_count = 4 if merged else 3
    table = doc.add_table(rows=row_count, cols=width)
    for row in range(row_count):
        for column in range(width):
            table.cell(row, column).text = f"{row},{column}"
    if merged:
        table.cell(1, omitted).merge(table.cell(2, omitted)).text = "vertical"
        # An empty physical merge must remain distinguishable from an omitted run.
        table.cell(3, omitted).merge(table.cell(3, omitted + 1)).text = ""

    gaps = [(1, "gridBefore"), (2, "gridAfter")]
    if merged:
        gaps.extend([(3, "gridBefore"), (3, "gridAfter")])
    for row, attribute in gaps:
        tr = table.rows[row]._tr
        offset = OxmlElement(f"w:{attribute}")
        offset.set(qn("w:val"), str(omitted))
        tr.get_or_add_trPr().append(offset)
        for _ in range(omitted):
            tr.remove(tr.tc_lst[0 if attribute == "gridBefore" else -1])

    path = tmp_path / "sparse.docx"
    doc.save(str(path))
    result, markdown = _import(tmp_path, path)
    assert result.success, result.error
    recovered = _read_structural_table(markdown)
    assert (recovered.row_count, recovered.column_count) == (row_count, width)
    for row, attribute in gaps:
        start = 0 if attribute == "gridBefore" else width - omitted
        for column in range(start, start + omitted):
            cell = recovered.anchor_at(row, column)
            assert (cell.row, cell.column, cell.row_span, cell.column_span) == (row, column, 1, 1)
            assert cell.plain_text() == ""
    assert recovered.anchor_at(1, width - 1).plain_text() == f"1,{width - 1}"
    assert recovered.anchor_at(2, 0).plain_text() == "2,0"
    spans = [
        (c.row, c.column, c.row_span, c.column_span) for c in recovered.cells if c.row_span > 1 or c.column_span > 1
    ]
    assert spans == ([(1, omitted, 2, 1), (3, omitted, 1, 2)] if merged else [])


def _metadata(markdown: str) -> list[dict[str, Any]]:
    analysis = analyze_document_semantics(parse_markdown_text(markdown), current_v3=True)
    assert not analysis.has_errors, analysis.diagnostics
    return [node["_document_semantics_table"] for node in analysis.ast if node["type"] == "table"]


def _disable_styles(document: Any, *, value: str = "0") -> None:
    for table in document.tables:
        for marker in list(table._tbl.iter(qn("w:cnfStyle"))):
            marker.getparent().remove(marker)
        look = table._tbl.tblPr.find(qn("w:tblLook"))
        look.set(qn("w:firstRow"), value)
        look.set(qn("w:firstColumn"), value)


@pytest.mark.parametrize("repeat, expected", [("true", "always"), ("false", "never"), (None, "inherit")])
@pytest.mark.parametrize("disabled", ["0", "false", "off"])
def test_direct_file_roles_merges_and_repeat_policy_survive_style_edits(
    tmp_path: Path, repeat: str | None, expected: str, disabled: str
) -> None:
    path = _export(tmp_path, _SOURCE + (f"{{repeat-header={repeat}}}\n" if repeat is not None else ""))
    with ZipFile(path) as package:
        maps = [
            etree.fromstring(package.read(name))
            for name in package.namelist()
            if name.startswith("customXml/item") and name.endswith(".xml") and "/" not in name[len("customXml/") :]
        ]
        [role_map] = [root for root in maps if root.tag == "{urn:docwen:table-roles:v1}tableRoles"]
        assert set(role_map[0].attrib) == {"bookmark", "rows", "columns", "shape"}
        assert (role_map[0].get("rows"), role_map[0].get("columns")) == ("2", "1")
        assert b"w:gridSpan" in package.read("word/document.xml")
        assert b"w:vMerge" in package.read("word/document.xml")

    document: Any = Document(str(path))
    table = document.tables[0]
    markers = list(table._tbl.iter(qn("w:tblHeader")))
    assert len(markers) == (2 if repeat is not None else 0)
    assert all(marker.get(qn("w:val")) == ("1" if repeat == "true" else "0") for marker in markers)
    _disable_styles(document, value=disabled)
    document.save(str(path))
    edited_bytes = path.read_bytes()

    result, markdown = _import(tmp_path, path)

    assert result.success, result.error
    assert all(item.level == "info" for item in result.diagnostics)
    [metadata] = _metadata(markdown)
    assert (metadata["header_rows"], metadata["header_columns"], metadata["repeat_header"]) == (2, 1, expected)
    assert [
        (anchor["row"], anchor["column"], anchor["row_span"], anchor["column_span"]) for anchor in metadata["anchors"]
    ] == [
        (0, 0, 1, 1),
        (0, 1, 1, 2),
        (1, 0, 1, 1),
        (1, 1, 1, 1),
        (1, 2, 1, 1),
        (2, 0, 2, 1),
        (2, 1, 1, 1),
        (2, 2, 1, 1),
        (3, 1, 1, 1),
        (3, 2, 1, 1),
    ]
    assert path.read_bytes() == edited_bytes


def test_direct_file_text_edits_and_table_moves_keep_distinct_roles(tmp_path: Path) -> None:
    second = "| Second | B | C |\n| --- | --- || --- |\n| A | D | E |\n| F | G | H |\n| I | J | K |\n"
    path = _export(tmp_path, _SOURCE + "\nBetween tables.\n\n" + second)
    document: Any = Document(str(path))
    _disable_styles(document)
    document.tables[0].cell(2, 1).text = "Current edited value"
    moved = document.tables[1]._tbl
    document.element.body.insert(0, moved)
    document.save(str(path))

    result, markdown = _import(tmp_path, path)

    assert result.success, result.error
    assert all(item.level == "info" for item in result.diagnostics)
    assert [(item["header_rows"], item["header_columns"]) for item in _metadata(markdown)] == [(1, 2), (2, 1)]
    assert markdown.index("Second") < markdown.index("Region")
    assert "Current edited value" in markdown
    assert "| North | 10 |" not in markdown


@pytest.mark.parametrize("edit", ["add_row", "merge", "delete_binding"])
def test_direct_file_stale_roles_warn_and_use_current_geometry(tmp_path: Path, edit: str) -> None:
    path = _export(tmp_path, _SOURCE)
    document: Any = Document(str(path))
    _disable_styles(document)
    table = document.tables[0]
    if edit == "add_row":
        table.add_row()
    elif edit == "merge":
        table.cell(2, 1).merge(table.cell(2, 2))
    else:
        for marker in list(table._tbl.iter(qn("w:bookmarkStart"))) + list(table._tbl.iter(qn("w:bookmarkEnd"))):
            marker.getparent().remove(marker)
    document.save(str(path))

    result, markdown = _import(tmp_path, path)

    assert result.success, result.error
    assert [item.code for item in result.diagnostics if item.level != "info"] == ["DOCX2MD-TABLE-ROLES-STALE"]
    [metadata] = _metadata(markdown)
    assert (metadata["header_rows"], metadata["header_columns"]) == (0, 0)
    assert metadata["row_count"] == (5 if edit == "add_row" else 4)
    if edit == "merge":
        assert any(
            anchor["row"] == 2 and anchor["column"] == 1 and anchor["column_span"] == 2
            for anchor in metadata["anchors"]
        )


def test_direct_file_native_pagination_does_not_expand_verified_header_roles(tmp_path: Path) -> None:
    path = _export(tmp_path, _SOURCE)
    document: Any = Document(str(path))
    _disable_styles(document)
    for row in document.tables[0].rows[:3]:
        repeat = OxmlElement("w:tblHeader")
        repeat.set(qn("w:val"), "1")
        row._tr.get_or_add_trPr().append(repeat)
    document.save(str(path))

    result, markdown = _import(tmp_path, path)

    assert result.success, result.error
    [metadata] = _metadata(markdown)
    assert (metadata["header_rows"], metadata["header_columns"], metadata["repeat_header"]) == (2, 1, "always")


def test_direct_file_disabled_output_dialect_keeps_explicit_flattening_warning(tmp_path: Path) -> None:
    path = _export(tmp_path, _SOURCE + "{repeat-header=true}\n")
    result, markdown = _import(tmp_path, path, structural=False)

    assert result.success, result.error
    assert "docwen.conversion.markdown_extension.structural_tables.flattened" in [
        item.code for item in result.diagnostics
    ]
    assert "repeat-header" not in markdown
    assert "||" not in markdown


@pytest.mark.parametrize("repeat, expected", [("true", "always"), ("false", "never"), (None, "inherit")])
@pytest.mark.parametrize("structural", [False, True])
def test_direct_file_ordinary_table_repeat_only_output_policy(
    tmp_path: Path, repeat: str | None, expected: str, structural: bool
) -> None:
    source = "| Name | Value |\n| --- | --- |\n| A | 1 |\n"
    if repeat is not None:
        source += f"{{repeat-header={repeat}}}\n"
    path = _export(tmp_path, source)

    result, markdown = _import(tmp_path, path, structural=structural)

    assert result.success, result.error
    [metadata] = _metadata(markdown)
    assert (metadata["header_rows"], metadata["header_columns"]) == (1, 0)
    assert all(anchor["row_span"] == anchor["column_span"] == 1 for anchor in metadata["anchors"])
    assert metadata["repeat_header"] == (expected if structural else "inherit")
    assert [item.code for item in result.diagnostics if item.level != "info"] == (
        ["docwen.conversion.markdown_extension.structural_tables.flattened"]
        if not structural and repeat == "true"
        else []
    )


def test_direct_file_multilevel_header_borders_survive_style_edits_without_semantic_changes(tmp_path: Path) -> None:
    source = (Path(__file__).resolve().parents[1] / "fixtures/markdown/multirow-three-line.md").read_text(
        encoding="utf-8"
    )
    expected = _metadata(source)
    path = _export(tmp_path, source)
    document: Any = Document(str(path))
    expected_lines = [
        {(0, 2, 2), (1, 0, 1), (1, 1, 1), (1, 2, 1), (1, 3, 1)},
        {(0, 1, 4), (1, 1, 2), (1, 3, 2), *((2, col, 1) for col in range(5))},
        {(1, 1, 2), *((2, col, 1) for col in range(4))},
    ]
    for table, wanted in zip(document.tables, expected_lines, strict=True):
        actual = set()
        for row_index, row in enumerate(table._tbl.findall(qn("w:tr"))):
            column = 0
            for cell in row.findall(qn("w:tc")):
                span = cell.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
                width = int(span.get(qn("w:val"))) if span is not None else 1
                bottom = cell.find(f"{qn('w:tcPr')}/{qn('w:tcBorders')}/{qn('w:bottom')}")
                if bottom is not None and bottom.get(qn("w:val")) == "single":
                    actual.add((row_index, column, width))
                column += width
        assert actual == wanted
    _disable_styles(document)
    document.save(str(path))

    result, markdown = _import(tmp_path, path)

    assert result.success, result.error
    assert all(item.level == "info" for item in result.diagnostics)
    actual = _metadata(markdown)
    assert [(item["header_rows"], item["header_columns"], item["repeat_header"]) for item in actual] == [
        (2, 2, "inherit"),
        (3, 1, "always"),
        (3, 1, "never"),
    ]
    for before, after in zip(expected, actual, strict=True):
        assert [
            (cell["row"], cell["column"], cell["row_span"], cell["column_span"], extract_text_content(cell["children"]))
            for cell in before["anchors"]
        ] == [
            (cell["row"], cell["column"], cell["row_span"], cell["column_span"], extract_text_content(cell["children"]))
            for cell in after["anchors"]
        ]
