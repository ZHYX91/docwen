"""DOCX and structural Markdown agree on complete, unsplit table roles."""

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docwen_core.docx_table_roles import inject_table_roles, prepare_table_roles
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.semantic_document import SemanticTable, derive_table_header_shape
from docwen_plugin_markdown.document_semantics import annotate_table_semantics
from docwen_plugin_markdown.mistune_extensions import parse_markdown_text
from docwen_plugin_markdown.to_docx.content import freeze_markdown

from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

pytestmark = pytest.mark.contract


def _hint(properties, flag):
    style = OxmlElement("w:cnfStyle")
    style.set(qn(f"w:{flag}"), "1")
    style.set(qn("w:val"), "100000000000" if flag == "firstRow" else "001000000000")
    properties.append(style)


def _vertical_table(doc):
    table = doc.add_table(rows=3, cols=2)
    table.cell(0, 0).merge(table.cell(1, 0)).text = "Area"
    for row, name in enumerate(("North", "South", "East")):
        table.cell(row, 1).text = name
    return table


def _convert(tmp_path, doc, structural=True, *, carrier=None):
    source = tmp_path / "table.docx"
    doc.save(str(source))
    inject_table_roles(source, carrier)
    options = {"markdown_extensions": {"output": {"structural_tables": structural}}}
    return DocumentPlugin().convert(_context(tmp_path, source, request_id="table", config={}, options=options))


def _read_back(markdown):
    ast = parse_markdown_text(markdown, extensions=MarkdownExtensions(structural_tables=True))
    nodes, diagnostics = annotate_table_semantics(ast)
    assert not diagnostics
    [table] = [block for block in freeze_markdown(nodes).document.blocks if isinstance(block, SemanticTable)]
    return table


@pytest.mark.parametrize("structural", [True, False])
@pytest.mark.parametrize("hint", ["style", "repeat", "default"])
def test_vertical_merge_rejects_only_crossing_row_hint(tmp_path, trees, structural, hint):
    doc = Document()
    table = _vertical_table(doc)
    if hint == "style":
        _hint(table.rows[0]._tr.get_or_add_trPr(), "firstRow")
    elif hint == "repeat":
        table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    result = _convert(tmp_path, doc, structural)
    markdown = _markdown_from_result(result)
    assert all(name in markdown for name in ("Area", "North", "South", "East"))
    [loss] = [d for d in result.diagnostics if d.code == "DOCX-TABLE-HEADER-CONFLICT"]
    assert "document.xml" in loss.location and "w:tr[1]/w:tc[1]" in loss.location
    [original] = trees[0].blocks
    assert derive_table_header_shape(original) == (0, 0)
    assert original.repeat_header == "inherit" and "repeat-header" not in markdown
    if structural:
        recovered = _read_back(markdown)
        assert derive_table_header_shape(recovered) == (0, 0)
        assert recovered.anchor_at(0, 0).row_span == 2


def test_column_conflict_preserves_repeating_header_rows(tmp_path, trees):
    doc = Document()
    table = _vertical_table(doc)
    for row in table.rows[:2]:
        row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    _hint(table.cell(0, 0)._tc.get_or_add_tcPr(), "firstColumn")
    table.cell(2, 0).merge(table.cell(2, 1)).text = "East"
    result = _convert(tmp_path, doc)
    recovered = _read_back(_markdown_from_result(result))
    [loss] = [d for d in result.diagnostics if d.code == "DOCX-TABLE-HEADER-CONFLICT"]
    assert "w:tr[3]/w:tc" in loss.location
    assert derive_table_header_shape(trees[0].blocks[0]) == derive_table_header_shape(recovered) == (2, 0)
    assert recovered.repeat_header == "always"
    assert recovered.anchor_at(2, 0).column_span == 2


def test_vertical_merge_preserves_independent_header_column(tmp_path, trees):
    doc = Document()
    table = _vertical_table(doc)
    _hint(table.cell(0, 0)._tc.get_or_add_tcPr(), "firstColumn")
    result = _convert(tmp_path, doc)
    recovered = _read_back(_markdown_from_result(result))
    assert derive_table_header_shape(trees[0].blocks[0]) == derive_table_header_shape(recovered) == (0, 1)
    assert recovered.anchor_at(0, 0).row_span == 2


def test_verified_role_crossing_is_not_downgraded(tmp_path):
    doc = Document()
    table = _vertical_table(doc)
    _hint(table.rows[0]._tr.get_or_add_trPr(), "firstRow")
    _hint(table.cell(0, 0)._tc.get_or_add_tcPr(), "firstColumn")
    carrier = prepare_table_roles(doc)
    assert carrier
    result = _convert(tmp_path, doc, carrier=carrier)
    assert not result.success and result.error is not None
    assert "verified" in result.error.message.lower() and "w:tc" in result.error.message
