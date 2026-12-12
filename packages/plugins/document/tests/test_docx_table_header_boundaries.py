"""Native DOCX table roles cannot split merged cells."""

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from tests.support.docx_tables import add_header_boundary_table

from docwen_core.docx_table_roles import inject_table_roles, prepare_table_roles
from docwen_core.models.semantic_document import derive_table_header_shape

from ._request_scoped_docx_policy_support import DocumentPlugin, _context, _markdown_from_result

pytestmark = pytest.mark.contract


def _convert(tmp_path, doc, structural=True, *, carrier=None):
    source = tmp_path / "table.docx"
    doc.save(str(source))
    inject_table_roles(source, carrier)
    options = {"markdown_extensions": {"output": {"structural_tables": structural}}}
    return DocumentPlugin().convert(_context(tmp_path, source, request_id="table", config={}, options=options))


@pytest.mark.parametrize("structural", [True, False])
@pytest.mark.parametrize("hint", ["style", "repeat", "default"])
def test_vertical_merge_rejects_only_crossing_row_hint(tmp_path, trees, structural, hint):
    doc = Document()
    add_header_boundary_table(doc, hint)
    result = _convert(tmp_path, doc, structural)
    markdown = _markdown_from_result(result)
    assert all(name in markdown for name in ("Area", "North", "South", "East"))
    [loss] = [d for d in result.diagnostics if d.code == "DOCX-TABLE-HEADER-CONFLICT"]
    assert "document.xml" in loss.location and "w:tr[1]/w:tc[1]" in loss.location
    [original] = trees[0].blocks
    assert derive_table_header_shape(original) == (0, 0)
    assert original.repeat_header == "inherit" and "repeat-header" not in markdown
    assert original.anchor_at(0, 0).row_span == 2


def test_column_conflict_preserves_repeating_header_rows(tmp_path, trees):
    doc = Document()
    add_header_boundary_table(doc, "column_conflict")
    result = _convert(tmp_path, doc)
    assert "East" in _markdown_from_result(result)
    [loss] = [d for d in result.diagnostics if d.code == "DOCX-TABLE-HEADER-CONFLICT"]
    assert "w:tr[3]/w:tc" in loss.location
    [original] = trees[0].blocks
    assert derive_table_header_shape(original) == (2, 0)
    assert original.repeat_header == "always"
    assert original.anchor_at(2, 0).column_span == 2


def test_vertical_merge_preserves_independent_header_column(tmp_path, trees):
    doc = Document()
    add_header_boundary_table(doc, "column")
    result = _convert(tmp_path, doc)
    assert "Area" in _markdown_from_result(result)
    [original] = trees[0].blocks
    assert derive_table_header_shape(original) == (0, 1)
    assert original.anchor_at(0, 0).row_span == 2


def test_verified_role_crossing_is_not_downgraded(tmp_path):
    doc = Document()
    add_header_boundary_table(doc, "verified")
    carrier = prepare_table_roles(doc)
    assert carrier
    result = _convert(tmp_path, doc, carrier=carrier)
    assert not result.success and result.error is not None
    assert "verified" in result.error.message.lower() and "w:tc" in result.error.message


def _legacy_horizontal_table(continuation=""):
    doc = Document()
    table = doc.add_table(rows=2, cols=3)
    for cell, value in zip(table.rows[0].cells, ("A", "B", "C"), strict=True):
        cell.text = value
    table.cell(1, 0).text = "main"
    table.cell(1, 1).text = continuation
    table.cell(1, 2).text = "tail"
    for index, value in enumerate(("restart", "continue")):
        merge = OxmlElement("w:hMerge")
        merge.set(qn("w:val"), value)
        table.cell(1, index)._tc.get_or_add_tcPr().append(merge)
    return doc


@pytest.mark.parametrize("structural", [True, False])
def test_legacy_horizontal_merge_follows_structural_output_policy(tmp_path, trees, structural):
    result = _convert(tmp_path, _legacy_horizontal_table(), structural)
    markdown = _markdown_from_result(result)
    [original] = trees[0].blocks
    assert original.anchor_at(1, 0).column_span == 2
    assert ("| main | < | tail |" if structural else "| main | main | tail |") in markdown
    losses = [
        d for d in result.diagnostics if d.code == "docwen.conversion.markdown_extension.structural_tables.flattened"
    ]
    assert len(losses) == int(not structural)


def test_legacy_horizontal_merge_does_not_discard_another_authored_cell(tmp_path):
    result = _convert(tmp_path, _legacy_horizontal_table("important"))
    assert not result.success and not result.artifacts
    [error] = result.diagnostics
    assert error.code == "DOCX-TABLE-HMERGE-INVALID"
    assert "w:tr[2]/w:tc[2]" in error.location
