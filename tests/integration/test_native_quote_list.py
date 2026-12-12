"""Word quote style alone does not cancel a native list marker."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any
from unittest.mock import Mock

import pytest
from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Inches
from markdown_it import MarkdownIt

from docwen_core.text.ocr import OcrOutcome, OcrStatus
from tests.integration.test_docx_linked_image_ocr import _PNG
from tests.integration.test_empty_list_items import _read_list

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]


@pytest.mark.parametrize("numbered", [True, False], ids=["item", "continuation"])
@pytest.mark.parametrize("image", [False, True], ids=["text", "ocr"])
def test_native_quoted_item_and_continuation(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, numbered: bool, image: bool
) -> None:
    recognize = Mock(return_value=OcrOutcome(OcrStatus.SUCCESS, text="recognized line"))
    monkeypatch.setattr("docwen_core.text.ocr.run_ocr_outcome", recognize)
    word = Document()
    for text in ("first", "second", "third"):
        paragraph = word.add_paragraph(text, "Quote" if text == "second" else "Normal")
        if text == "second" and not numbered:
            paragraph.paragraph_format.left_indent = Inches(1)
        else:
            number = paragraph._p.get_or_add_pPr().get_or_add_numPr()
            number.get_or_add_ilvl().val = 0
            number.get_or_add_numId().val = 5
        if image and text == "second":
            paragraph.add_run().add_picture(BytesIO(_PNG))
    source = tmp_path / "quote.docx"
    word.save(source)
    body = _read_list(round_trip_runtime, source, tmp_path, preserve_resources=False, recognize_text=image)
    assert recognize.call_count == int(image)
    lines = body.splitlines()
    assert lines[0] == "1. first"
    assert lines[-1] == ("3. third" if numbered else "2. third")
    assert ("2. > second" if numbered else "> second") in [line.lstrip() for line in lines]
    tokens = MarkdownIt("commonmark").parse(body)
    assert sum(t.type == "ordered_list_open" for t in tokens) == 1
    assert sum(t.type == "list_item_open" for t in tokens) == (3 if numbered else 2)
    assert [t.level for t in tokens if t.type == "blockquote_open"] == ([2, 3] if image else [2])
    if image:
        assert any(t.type == "inline" and t.content == "recognized line" for t in tokens)


@pytest.mark.parametrize("empty", [False, True], ids=["page-break", "empty"])
def test_native_quote_advances_once_per_item(round_trip_runtime: Any, tmp_path: Path, empty: bool) -> None:
    word = Document()
    quote = word.add_paragraph(style="Quote")
    if not empty:
        quote.add_run("before").add_break(WD_BREAK.PAGE)
        quote.add_run("after")
    for paragraph in (quote, word.add_paragraph("next")):
        paragraph._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 5
    source = tmp_path / "quote.docx"
    word.save(source)
    body = _read_list(round_trip_runtime, source, tmp_path)
    assert body.splitlines()[0] == ("1. >" if empty else "1. > before")
    assert body.endswith("2. next")
    if not empty:
        assert "   > after" in body.splitlines()
    tokens = MarkdownIt("commonmark").parse(body)
    assert sum(t.type == "ordered_list_open" for t in tokens) == 1
    assert sum(t.type == "list_item_open" for t in tokens) == 2
