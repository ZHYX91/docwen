"""A list marker owns a paragraph even when its item has no visible text."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any
from unittest.mock import Mock

import pytest
from docx import Document
from docx.enum.text import WD_BREAK
from markdown_it import MarkdownIt

from docwen_core.text.ocr import OcrOutcome, OcrStatus
from tests.integration.test_docx_linked_image_ocr import _PNG
from tests.integration.test_formula_and_gongwen_source_content import _body, _bundle

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]


def _read_list(runtime: Any, source: Path, tmp_path: Path, **options: Any) -> str:
    recovered, _ = _bundle(
        runtime,
        source,
        tmp_path / "read",
        source_format="docx",
        capability="convert.docx.to_markdown",
        options=options,
    )
    return _body(recovered.read_text(encoding="utf-8"))[1]


@pytest.mark.parametrize(
    ("item", "expected", "levels"),
    [
        ("", ["2."], [0, 0, 0]),
        (" - child", ["2.", "    - child"], [0, 0, 1, 0]),
    ],
)
def test_empty_and_child_only_items_round_trip(
    round_trip_runtime: Any, tmp_path: Path, item: str, expected: list[str], levels: list[int]
) -> None:
    source = tmp_path / "ordered.md"
    source.write_text(f"1. one\n2.{item}\n3. three\n", encoding="utf-8")
    output, _ = _bundle(
        round_trip_runtime,
        source,
        tmp_path / "written",
        source_format="markdown",
        capability="convert.markdown_source.to_docx",
    )
    word = Document(output)
    bindings = word.element.xpath("//w:p/w:pPr/w:numPr")
    assert [int(binding.xpath("w:ilvl/@w:val")[0]) for binding in bindings] == levels
    assert len({binding.xpath("w:numId/@w:val")[0] for binding in bindings}) == 1
    body = _read_list(round_trip_runtime, output, tmp_path)
    assert [line for line in body.splitlines() if line] == ["1. one", *expected, "3. three"]
    tokens = MarkdownIt("commonmark").parse(body)
    assert [t.level for t in tokens if t.type == "list_item_open"] == [1 + 2 * level for level in levels]


@pytest.mark.parametrize("ocr", [False, True])
def test_hidden_image_without_recognition_text_keeps_its_list_number(
    round_trip_runtime: Any, tmp_path: Path, ocr: bool, monkeypatch: pytest.MonkeyPatch
) -> None:
    recognition = Mock(return_value=OcrOutcome(OcrStatus.NO_TEXT))
    monkeypatch.setattr("docwen_core.text.ocr.run_ocr_outcome", recognition)
    word = Document()
    for text in ("one", "", "three"):
        paragraph = word.add_paragraph(text)
        number = paragraph._p.get_or_add_pPr().get_or_add_numPr()
        number.get_or_add_numId().val = 5
        if not text:
            paragraph.add_run().add_picture(BytesIO(_PNG))
    source = tmp_path / "image.docx"
    word.save(source)
    body = _read_list(round_trip_runtime, source, tmp_path, preserve_resources=False, recognize_text=ocr)
    assert recognition.call_count == int(ocr)
    assert [line for line in body.splitlines() if line] == ["1. one", "2.", "3. three"]


def test_page_break_only_item_keeps_its_marker_before_the_separator(round_trip_runtime: Any, tmp_path: Path) -> None:
    word = Document()
    for text in ("one", "", "three"):
        paragraph = word.add_paragraph(text)
        paragraph._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 5
        if not text:
            paragraph.add_run().add_break(WD_BREAK.PAGE)
    source = tmp_path / "page.docx"
    word.save(source)
    body = _read_list(round_trip_runtime, source, tmp_path)
    assert [line.strip() for line in body.splitlines() if line] == ["1. one", "2.", "---", "3. three"]
