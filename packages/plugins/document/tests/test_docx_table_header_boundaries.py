"""Native DOCX table roles cannot split merged cells."""

import pytest
from docx import Document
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
