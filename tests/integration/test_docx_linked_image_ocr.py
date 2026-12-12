"""DOCX drawings retain their containing blocks and links when OCR is exported."""

from __future__ import annotations

import base64
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from markdown_it import MarkdownIt

from docwen_core.docx_semantics_v3 import DocxSemanticsV3Recovery
from docwen_core.text.ocr import OcrOutcome, OcrStatus
from docwen_plugin_markdown.document_semantics_v3 import analyze_markdown_semantics_v3
from tests.integration._round_trip_helper import _primary_path, _run, md_to_docx

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]

_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNUSFjAwMDAxAAGAA0qASTlOPBgAAAAAElFTkSuQmCC"
)
_TARGET = "https://example.invalid/diagram"
_OCR_LINES = ("First synthesized OCR line", "Second synthesized OCR line")


def _export_with_ocr(
    runtime: Any,
    source: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    *,
    placement: str = "main_md",
    preserve_resources: bool = True,
    image_mode: str = "file",
    recognize_text: bool = True,
):
    monkeypatch.setattr(
        "docwen_core.text.ocr.run_ocr_outcome",
        lambda *_args, **_kwargs: OcrOutcome(OcrStatus.SUCCESS, text="\n".join(_OCR_LINES)),
    )
    return _run(
        runtime,
        "docx-image-ocr",
        source,
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "markdown",
        options={
            "to_md_enable_ocr": recognize_text,
            "ocr_placement": placement,
            "to_md_keep_images": preserve_resources,
            "image_mode": image_mode,
        },
    )


def _assert_native_linked_picture(document: Any) -> None:
    [native_link] = document.element.xpath("//w:hyperlink[w:r/w:drawing]")
    assert document.part.rels[native_link.get(qn("r:id"))].target_ref == _TARGET
    [blip] = native_link.xpath(".//a:blip")
    assert document.part.related_parts[blip.get(qn("r:embed"))].blob == _PNG
    assert "synthesized" not in native_link.xml


def _add_native_linked_picture(word: Any, paragraph: Any, picture_path: Path) -> None:
    picture_run = paragraph.add_run()
    drawing = picture_run.add_picture(str(picture_path))
    drawing._inline.docPr.set("descr", "Badge")
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), word.part.relate_to(_TARGET, RT.HYPERLINK, is_external=True))
    hyperlink.append(picture_run._r)
    paragraph._p.append(hyperlink)


@pytest.mark.parametrize(
    ("container", "placement"),
    [("paragraph", "main_md"), ("table", "main_md"), ("sdt", "main_md"), ("paragraph", "image_md")],
)
def test_linked_native_picture_keeps_hyperlink_when_ocr_is_exported(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, container: str, placement: str
) -> None:
    picture_path = tmp_path / "badge.png"
    picture_path.write_bytes(_PNG)
    word = Document()
    if container == "table":
        table = word.add_table(rows=2, cols=1)
        table.cell(0, 0).text = "Header"
        paragraph = table.cell(1, 0).paragraphs[0]
    else:
        paragraph = word.add_paragraph()
    paragraph.add_run("Before ")
    _add_native_linked_picture(word, paragraph, picture_path)
    paragraph.add_run(" after.")
    if container == "sdt":
        wrapper = OxmlElement("w:sdt")
        content = OxmlElement("w:sdtContent")
        wrapper.append(content)
        paragraph._p.addprevious(wrapper)
        content.append(paragraph._p)
    source = tmp_path / "linked.docx"
    word.save(source)
    exported = _export_with_ocr(round_trip_runtime, source, tmp_path, monkeypatch, placement=placement)
    markdown = _primary_path(exported)
    primary = markdown.read_text(encoding="utf-8")
    [linked_line] = [line for line in primary.splitlines() if "[![Badge](" in line]
    assert f")]({_TARGET}) after." in linked_line
    fragments = [artifact for artifact in exported.artifacts if artifact.metadata.get("ocr") is True]
    if placement == "main_md":
        assert not fragments
        assert primary.index(linked_line) < primary.index("First synthesized OCR line")
        assert "\n> First synthesized OCR line\n> Second synthesized OCR line" in primary
    else:
        assert "First synthesized OCR line" not in primary
        [fragment] = fragments
        companion = Path(fragment.staging_path).read_text(encoding="utf-8")
        assert "First synthesized OCR line" in companion and "Second synthesized OCR line" in companion
        assert "![Badge](" not in companion

    reopened = Document(md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again"))
    _assert_native_linked_picture(reopened)


@pytest.mark.parametrize("placement", ["main_md", "image_md", None], ids=["primary", "sidecar", "no-ocr"])
def test_linked_table_image_ocr_stays_with_its_table_inside_a_content_control(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, placement: str | None
) -> None:
    picture = tmp_path / "badge.png"
    picture.write_bytes(_PNG)
    word = Document()
    table = word.add_table(rows=2, cols=1)
    table.cell(0, 0).text = "First table"
    _add_native_linked_picture(word, table.cell(1, 0).paragraphs[0], picture)
    tail = word.add_paragraph("Between tables.")
    following_table = word.add_table(rows=1, cols=1)
    following_table.cell(0, 0).text = "Second table"
    control = OxmlElement("w:sdt")
    content = OxmlElement("w:sdtContent")
    control.append(content)
    table._tbl.addprevious(control)
    for element in (table._tbl, tail._p, following_table._tbl):
        content.append(element)
    source = tmp_path / "table-control.docx"
    word.save(source)

    exported = _export_with_ocr(
        round_trip_runtime,
        source,
        tmp_path,
        monkeypatch,
        placement=placement or "main_md",
        recognize_text=placement is not None,
    )
    markdown = _primary_path(exported)
    body = markdown.read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    assert body.index(_TARGET) < body.index("Between tables.") < body.index("Second table")
    for line in _OCR_LINES:
        if placement == "main_md":
            assert body.count(line) == 1
            assert body.index(_TARGET) < body.index(line) < body.index("Between tables.")
        else:
            assert line not in body
    sidecars = [artifact for artifact in exported.artifacts if artifact.metadata.get("ocr") is True]
    assert len(sidecars) == int(placement == "image_md")
    if sidecars:
        assert all(line in Path(sidecars[0].staging_path).read_text(encoding="utf-8") for line in _OCR_LINES)

    restored = Document(md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again"))
    _assert_native_linked_picture(restored)
    assert len(restored.tables) == 2
    assert restored.tables[0]._tbl.xpath(".//w:hyperlink[w:r/w:drawing]")
    assert not restored.tables[1]._tbl.xpath(".//w:hyperlink[w:r/w:drawing]")


@pytest.mark.parametrize("quoted", [False, True], ids=["ordered-list", "ordered-list-in-quote"])
@pytest.mark.parametrize("hard_break", [False, True], ids=["inline", "after-hard-break"])
def test_linked_image_ocr_keeps_list_numbering_and_child_item(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, quoted: bool, hard_break: bool
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    image = f"[![Badge](badge.png)]({_TARGET}) after."
    image_item = ["2. Before  ", f"   {image}"] if hard_break else [f"2. Before {image}"]
    lines = ["1. First item.", *image_item, "   - Child of second item.", "3. Third item."]
    if quoted:
        lines = [*(f"> {line}" for line in lines), "", "^quoted-list"]
    authored = tmp_path / "list.md"
    authored.write_text("\n".join(lines) + "\n", encoding="utf-8")

    native = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")
    exported = _export_with_ocr(round_trip_runtime, native, tmp_path, monkeypatch)
    markdown = _primary_path(exported)
    text = markdown.read_text(encoding="utf-8")
    body = text.split("\n---\n", 1)[-1] if text.startswith("---\n") else text
    blocks = MarkdownIt("commonmark").parse(body)
    assert sum(block.type == "ordered_list_open" for block in blocks) == 1
    assert sum(block.type == "bullet_list_open" for block in blocks) == 1
    assert not any(block.type == "code_block" for block in blocks)
    assert body.index("after.") < body.index(_OCR_LINES[0]) < body.index("Child of second item.")
    if quoted:
        assert body.count("^quoted-list") == 1
        assert any(line.startswith(">") and _OCR_LINES[0] in line for line in body.splitlines())

    reopened = Document(md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again"))
    _assert_native_linked_picture(reopened)
    outer_items: list[str] = []
    child_items: list[str] = []
    for paragraph in reopened.element.xpath("//w:p"):
        text = "".join(run.text or "" for run in paragraph.xpath("./w:r/w:t"))
        if text.startswith(("First item.", "Before", "Third item.")):
            [num_id] = paragraph.xpath("./w:pPr/w:numPr/w:numId/@w:val")
            outer_items.append(num_id)
        if text == "Child of second item.":
            [num_id] = paragraph.xpath("./w:pPr/w:numPr/w:numId/@w:val")
            child_items.append(num_id)
    assert len(outer_items) == 3 and len(set(outer_items)) == 1 and outer_items[0] != "0"
    assert len(child_items) == 1 and child_items[0] != "0"


def test_linked_image_ocr_keeps_bullet_item_with_lazy_continuation(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    authored = tmp_path / "list.md"
    authored.write_bytes(f"- Before  \n  [![Badge](badge.png)]({_TARGET}) after.\n- Next.\n".encode())
    native = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")
    markdown = _primary_path(_export_with_ocr(round_trip_runtime, native, tmp_path, monkeypatch))
    body = markdown.read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    tokens = MarkdownIt("commonmark").parse(body)
    assert sum(token.type == "bullet_list_open" for token in tokens) == 1
    assert sum(token.type == "list_item_open" for token in tokens) == 2
    assert any(token.type == "blockquote_open" and token.level == 2 for token in tokens)
    reopened = Document(md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again"))
    _assert_native_linked_picture(reopened)
    [first, second] = reopened.element.xpath("//w:p[w:pPr/w:numPr/w:numId/@w:val > 0]")
    assert first.xpath("./w:pPr/w:numPr/w:numId/@w:val") == second.xpath("./w:pPr/w:numPr/w:numId/@w:val")


@pytest.mark.parametrize("preserve_resources", [True, False], ids=["with-picture", "without-picture"])
@pytest.mark.parametrize("inline", [False, True], ids=["standalone-picture", "inline-picture"])
@pytest.mark.parametrize("quoted", [False, True], ids=["list", "quoted-list"])
def test_ordinary_image_ocr_keeps_the_whole_numbered_list_anchor(
    round_trip_runtime: Any,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    preserve_resources: bool,
    inline: bool,
    quoted: bool,
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    image = "![Badge](badge.png)"
    second = f"Before {image} after." if inline else image
    authored_list = f"9. First.\n10. {second}\n11. Third.\n\n^owned-list"
    expected_anchors = {"owned-list": "list"}
    if quoted:
        authored_list = "\n".join(f"> {line}" if line else ">" for line in authored_list.splitlines())
        authored_list += "\n\n^owned-quote"
        expected_anchors["owned-quote"] = "block_quote"
    authored = tmp_path / "list.md"
    authored.write_text(f"{authored_list}\n\nTail.\n", encoding="utf-8")
    native = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")

    exported = _export_with_ocr(
        round_trip_runtime, native, tmp_path, monkeypatch, preserve_resources=preserve_resources
    )
    markdown = _primary_path(exported)
    body = markdown.read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    assert ("![" in body) is preserve_resources
    assert sum(artifact.kind == "image" for artifact in exported.artifacts) == int(preserve_resources)
    assert not any(artifact.metadata.get("ocr") is True for artifact in exported.artifacts)
    assert all(body.count(line) == 1 for line in _OCR_LINES)
    assert body.index(_OCR_LINES[0]) < body.index("11. Third.") < body.index("^owned-list") < body.index("Tail.")
    if inline:
        [image_item] = [
            line.removeprefix("> ") for line in body.splitlines() if line.removeprefix("> ").startswith("10. ")
        ]
        assert image_item.startswith("10. Before ") and image_item.endswith(" after.")
    tokens = MarkdownIt("commonmark").parse(body)
    assert sum(token.type == "ordered_list_open" for token in tokens) == 1
    assert sum(token.type == "list_item_open" for token in tokens) == 3
    assert any(token.type == "blockquote_open" and token.level == (3 if quoted else 2) for token in tokens)
    assert not any(token.type == "code_block" for token in tokens)

    restored = md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again")
    reopened = Document(restored)
    items = reopened.element.xpath("//w:p[w:pPr/w:numPr/w:numId/@w:val > 0]")
    assert len(items) == 3
    assert len({item.xpath("./w:pPr/w:numPr/w:numId/@w:val")[0] for item in items}) == 1
    assert items[0].text == "First." and items[2].text == "Third."
    assert len(items[1].xpath(".//w:drawing")) == int(preserve_resources)
    assert not reopened.element.xpath("//w:hyperlink[w:r/w:drawing]")
    recovery = DocxSemanticsV3Recovery.load(restored, reopened)
    for item in items:
        assert {
            group.anchor.source_id: group.anchor.block_kind for group in recovery.ordinary_anchor_groups(item)
        } == expected_anchors
    [tail] = reopened.element.xpath("//w:p[w:r/w:t = 'Tail.']")
    assert not recovery.ordinary_anchor_groups(tail)


@pytest.mark.parametrize("preserve_resources", [True, False], ids=["with-picture", "without-picture"])
def test_ordinary_image_ocr_keeps_a_numbered_list_inside_a_content_control(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, preserve_resources: bool
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    authored = tmp_path / "list.md"
    authored.write_text("9. First.\n10. ![Badge](badge.png)\n11. Third.\n", encoding="utf-8")
    initial = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")
    word = Document(initial)
    items = word.element.xpath("//w:p[w:pPr/w:numPr/w:numId/@w:val > 0]")
    assert len(items) == 3
    control = OxmlElement("w:sdt")
    content = OxmlElement("w:sdtContent")
    control.append(content)
    items[0].addprevious(control)
    for item in items:
        content.append(item)
    native = tmp_path / "list-control.docx"
    word.save(native)

    exported = _export_with_ocr(
        round_trip_runtime, native, tmp_path, monkeypatch, preserve_resources=preserve_resources
    )
    markdown = _primary_path(exported)
    body = markdown.read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    assert body.index("10. ") < body.index(_OCR_LINES[0]) < body.index("11. Third.")
    assert sum(artifact.kind == "image" for artifact in exported.artifacts) == int(preserve_resources)
    tokens = MarkdownIt("commonmark").parse(body)
    assert sum(token.type == "ordered_list_open" for token in tokens) == 1
    assert sum(token.type == "list_item_open" for token in tokens) == 3
    assert any(token.type == "blockquote_open" and token.level == 2 for token in tokens)

    restored = md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again")
    reopened = Document(restored)
    items = reopened.element.xpath("//w:p[w:pPr/w:numPr/w:numId/@w:val > 0]")
    assert len(items) == 3
    assert len({item.xpath("./w:pPr/w:numPr/w:numId/@w:val")[0] for item in items}) == 1
    assert len(items[1].xpath(".//w:drawing")) == int(preserve_resources)


def test_ocr_without_an_image_reference_uses_the_list_item_after_a_code_block(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    authored = tmp_path / "list.md"
    authored.write_text("9. First ![Badge](badge.png) item.\n10. Second.\n11. Third.\n\n^list\n", encoding="utf-8")
    initial = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")
    word = Document(initial)
    first_element = word.element.body[0]
    code = word.add_paragraph("example_code()", style="代码块")
    first_element.addprevious(code._p)
    native = tmp_path / "code-list.docx"
    word.save(native)

    exported = _export_with_ocr(round_trip_runtime, native, tmp_path, monkeypatch, preserve_resources=False)
    markdown = _primary_path(exported)
    body = markdown.read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    assert body.index("example_code()") < body.index("9. First") < body.index(_OCR_LINES[0]) < body.index("10. Second.")
    assert "\n   > " + _OCR_LINES[0] in body
    tokens = MarkdownIt("commonmark").parse(body)
    assert sum(token.type == "fence" for token in tokens) == 1
    assert sum(token.type == "ordered_list_open" for token in tokens) == 1
    assert sum(token.type == "list_item_open" for token in tokens) == 3

    restored = md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again")
    reopened = Document(restored)
    items = reopened.element.xpath("//w:p[w:pPr/w:numPr/w:numId/@w:val > 0]")
    assert len(items) == 3
    assert len({item.xpath("./w:pPr/w:numPr/w:numId/@w:val")[0] for item in items}) == 1
    recovery = DocxSemanticsV3Recovery.load(restored, reopened)
    for item in items:
        [group] = recovery.ordinary_anchor_groups(item)
        assert (group.anchor.source_id, group.anchor.block_kind) == ("list", "list")


def test_hidden_and_deleted_drawings_cannot_add_ocr_to_primary_markdown(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    picture = tmp_path / "badge.png"
    picture.write_bytes(_PNG)
    word = Document()
    paragraph = word.add_paragraph("Visible text.")
    hidden = paragraph.add_run()
    hidden.font.hidden = True
    hidden.add_picture(str(picture))
    deleted = paragraph.add_run()
    deleted.add_picture(str(picture))
    deletion = OxmlElement("w:del")
    paragraph._p.append(deletion)
    deletion.append(deleted._r)
    paragraph.add_run().add_picture(str(picture))
    native = tmp_path / "visible.docx"
    word.save(native)

    exported = _export_with_ocr(round_trip_runtime, native, tmp_path, monkeypatch, preserve_resources=False)
    body = _primary_path(exported).read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    assert "Visible text." in body
    assert "![" not in body
    assert all(body.count(line) == 1 for line in _OCR_LINES)


@pytest.mark.parametrize(
    ("preserve_resources", "image_mode"), [(False, "file"), (True, "omit")], ids=["no-resources", "no-reference"]
)
@pytest.mark.parametrize("container", ["paragraph", "quote", "list", "quoted-list"])
def test_ocr_only_linked_picture_keeps_its_native_container(
    round_trip_runtime: Any,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    container: str,
    preserve_resources: bool,
    image_mode: str,
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    image = f"[![Badge](badge.png)]({_TARGET})"
    authored_body = f"9. First.\n10. {image}\n11. Third.\n" if "list" in container else image + "\n"
    if "quote" in container:
        authored_body = "\n".join(f"> {line}" for line in authored_body.splitlines()) + "\n\n^authored-quote\n"
    authored = tmp_path / "photo.md"
    authored.write_text(authored_body, encoding="utf-8")
    native = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")

    exported = _export_with_ocr(
        round_trip_runtime, native, tmp_path, monkeypatch, preserve_resources=preserve_resources, image_mode=image_mode
    )
    markdown = _primary_path(exported)
    body = markdown.read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    assert "![" not in body and _TARGET not in body
    assert all(body.count(line) == 1 for line in _OCR_LINES)
    assert sum(artifact.kind == "image" for artifact in exported.artifacts) == int(preserve_resources)
    tokens = MarkdownIt("commonmark").parse(body)
    if "quote" in container:
        assert body.count("^authored-quote") == 1
        assert sum(token.type == "blockquote_open" for token in tokens) == 2
    if "list" in container:
        assert "11. Third." in body
        assert sum(token.type == "ordered_list_open" for token in tokens) == 1
        assert sum(token.type == "list_item_open" for token in tokens) == 3
    reopened = Document(md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again"))
    assert not reopened.element.xpath("//w:drawing|//w:hyperlink")
    if "list" in container:
        native_ids = reopened.element.xpath("//w:pPr/w:numPr/w:numId/@w:val")
        assert len([num_id for num_id in native_ids if num_id != "0"]) == 3
        assert len(set(native_ids) - {"0"}) == 1


@pytest.mark.parametrize("placement", ["main_md", "image_md"])
@pytest.mark.parametrize("mixed", [False, True], ids=["image-only", "mixed-label"])
def test_omitted_linked_picture_keeps_ocr_placement_and_visible_label(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, placement: str, mixed: bool
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    label = "Open ![Badge](badge.png)" if mixed else "![Badge](badge.png)"
    authored = tmp_path / "photo.md"
    authored.write_text(f"1. First.\n2. [{label}]({_TARGET})\n3. Third.\n", encoding="utf-8")
    native = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")
    exported = _export_with_ocr(
        round_trip_runtime, native, tmp_path, monkeypatch, preserve_resources=False, placement=placement
    )
    body = _primary_path(exported).read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    main = placement == "main_md"
    assert (_TARGET in body) is mixed
    assert "3. Third." in body
    assert sum(token.type == "list_item_open" for token in MarkdownIt().parse(body)) == 3
    assert all((line in body) is main for line in _OCR_LINES)
    fragments = [artifact for artifact in exported.artifacts if artifact.metadata.get("ocr") is True]
    assert len(fragments) == int(not main)
    if fragments:
        sidecar = Path(fragments[0].staging_path)
        item = body.split("2. ", 1)[1].split("3. Third.", 1)[0]
        assert sidecar.stem in item
        if mixed:
            assert item.index(_TARGET) < item.index(sidecar.stem)
        companion = sidecar.read_text(encoding="utf-8")
        assert all(line in companion for line in _OCR_LINES)


@pytest.mark.parametrize("recognize_text", [False, True], ids=["no-ocr", "main-ocr"])
@pytest.mark.parametrize(
    ("quoted", "marker", "item_anchor"),
    [
        (False, "", False),
        (True, "", False),
        (False, "-", False),
        (False, "1.", False),
        (False, "10.", False),
        (True, "10.", False),
        (False, "10.", True),
    ],
    ids=["table", "quote", "bullet", "ordered-single-digit", "ordered-two-digits", "ordered-in-quote", "anchored-item"],
)
def test_linked_table_image_ocr_keeps_the_table_anchor(
    round_trip_runtime: Any,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    quoted: bool,
    marker: str,
    item_anchor: bool,
    recognize_text: bool,
) -> None:
    (tmp_path / "badge.png").write_bytes(_PNG)
    table_lines = ["| Header |", "| --- |", f"| [![Badge](badge.png)]({_TARGET}) |", "", "^owned-table"]
    expected = {"owned-table": "table"}
    authored_lines = table_lines
    if marker:
        indent = " " * (len(marker) + 1)
        previous = ["9. Previous item."] if marker == "10." else []
        lead = f"{marker} Lead." + (" ^owned-item" if item_anchor else "")
        authored_lines = [
            *previous,
            lead,
            "",
            *(indent + line if line else "" for line in table_lines),
            "",
            f"{indent}Continuation.",
            "",
            "^owned-list",
        ]
        expected["owned-list"] = "list"
        if item_anchor:
            expected["owned-item"] = "list_item"
    if quoted:
        authored_lines = [*(f"> {line}" if line else ">" for line in authored_lines), "", "^outer"]
        expected["outer"] = "block_quote"
    authored = tmp_path / "table.md"
    authored.write_text("\n".join(authored_lines) + "\n", encoding="utf-8")
    native = md_to_docx(round_trip_runtime, authored, tmp_path / "initial-word")
    markdown = _primary_path(
        _export_with_ocr(round_trip_runtime, native, tmp_path, monkeypatch, recognize_text=recognize_text)
    )
    body = markdown.read_text(encoding="utf-8").split("\n---\n", 1)[-1]
    analysis = analyze_markdown_semantics_v3(body, input_id=markdown.name)
    assert not analysis.has_errors, analysis.diagnostics
    assert {item["id"]: item["block_kind"] for item in analysis.projection["anchors"]} == expected
    if recognize_text:
        assert body.index("^owned-table") < body.index(_OCR_LINES[0])
        for owner in expected.keys() - {"owned-table", "owned-item"}:
            assert body.index(_OCR_LINES[-1]) < body.index(f"^{owner}")
    else:
        assert all(line not in body for line in _OCR_LINES)
    if marker:
        prefix = "\n" + ("> " if quoted else "") + indent
        assert f"{prefix}| Header |" in body
        assert f"{prefix}^owned-table" in body
        assert f"{prefix}Continuation." in body
        if recognize_text:
            assert f"{prefix}> {_OCR_LINES[0]}" in body

    restored = md_to_docx(round_trip_runtime, markdown, tmp_path / "word-again")
    reopened = Document(restored)
    _assert_native_linked_picture(reopened)
    [table] = reopened.element.xpath("//w:tbl")
    recovery = DocxSemanticsV3Recovery.load(restored, reopened)
    assert {
        group.anchor.source_id: group.anchor.block_kind for group in recovery.ordinary_anchor_groups(table)
    } == expected
