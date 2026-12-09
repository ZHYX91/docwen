"""Markdown and Document plugin caption interoperability contracts."""

from __future__ import annotations

import base64
import hashlib
import json
from dataclasses import asdict
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches

from docwen_core.docx_resolved_numbering_recovery import ResolvedNumberingV4Recovery
from docwen_core.docx_semantics_v3 import DocxSemanticsV3Recovery
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest, OutputPolicy
from docwen_core.models.resolved_numbering import (
    NUMBERING_EXPORT_PLAN_MEDIA_TYPE,
    RESOLVED_DOCUMENT_MEDIA_TYPE,
    CaptionMaterialization,
    NumberingTarget,
    ResolvedDocument,
    ResolvedDocumentTarget,
    ResolvedEmbeddedResource,
    ResolvedNumberingPlan,
    ResolvedReference,
    ResolvedResourceOccurrence,
    canonicalize_numbering_plan,
)
from docwen_core.text.ocr import OcrOutcome, OcrStatus
from tests.integration._round_trip_helper import _primary_path, _run, docx_to_md, md_to_docx

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]


@pytest.mark.parametrize(
    ("container", "placement"),
    [("paragraph", "main_md"), ("table", "main_md"), ("sdt", "main_md"), ("paragraph", "image_md")],
)
def test_linked_native_picture_keeps_hyperlink_when_ocr_is_exported(
    round_trip_runtime: Any, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, container: str, placement: str
) -> None:
    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNUSFjAwMDAxAAGAA0qASTlOPBgAAAAAElFTkSuQmCC"
    )
    picture_path = tmp_path / "badge.png"
    picture_path.write_bytes(png)
    word = Document()
    if container == "table":
        table = word.add_table(rows=2, cols=1)
        table.cell(0, 0).text = "Header"
        paragraph = table.cell(1, 0).paragraphs[0]
    else:
        paragraph = word.add_paragraph()
    paragraph.add_run("Before ")
    picture_run = paragraph.add_run()
    drawing = picture_run.add_picture(str(picture_path))
    drawing._inline.docPr.set("descr", "Badge")
    target = "https://example.invalid/diagram"
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), word.part.relate_to(target, RT.HYPERLINK, is_external=True))
    hyperlink.append(picture_run._r)
    paragraph._p.append(hyperlink)
    paragraph.add_run(" after.")
    if container == "sdt":
        wrapper = OxmlElement("w:sdt")
        content = OxmlElement("w:sdtContent")
        wrapper.append(content)
        paragraph._p.addprevious(wrapper)
        content.append(paragraph._p)
    source = tmp_path / "linked.docx"
    word.save(source)
    ocr_text = "First synthesized OCR line\nSecond synthesized OCR line"
    monkeypatch.setattr(
        "docwen_core.text.ocr.run_ocr_outcome",
        lambda *_args, **_kwargs: OcrOutcome(OcrStatus.SUCCESS, text=ocr_text),
    )

    exported = _run(
        round_trip_runtime,
        "linked-image-ocr",
        source,
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "markdown",
        options={"to_md_enable_ocr": True, "ocr_placement": placement},
    )
    markdown = _primary_path(exported)
    primary = markdown.read_text(encoding="utf-8")
    [linked_line] = [line for line in primary.splitlines() if "[![Badge](" in line]
    assert f")]({target}) after." in linked_line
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
    [native_link] = reopened.element.xpath("//w:hyperlink[w:r/w:drawing]")
    assert reopened.part.rels[native_link.get(qn("r:id"))].target_ref == target
    [blip] = native_link.xpath(".//a:blip")
    assert reopened.part.related_parts[blip.get(qn("r:embed"))].blob == png
    assert "synthesized" not in native_link.xml


def test_structural_comment_body_is_absent_from_visible_docx(round_trip_runtime: Any, tmp_path: Path) -> None:
    source_path = tmp_path / "protected-tables.md"
    source = (
        "Visible before.\n\n"
        "%%\n| Hidden root | < |\n| - | - |\n| secret | secret |\n%%\n\n"
        "> %%\n> | Hidden nested | < |\n> | - | - |\n> | secret | secret |\n> %%\n\n"
        "- %%\n  | Hidden list | < |\n  | - | - |\n  | secret | secret |\n  %%\n\n"
        "> - %%\n>   | Hidden quote list | < |\n>   | - | - |\n>   | secret | secret |\n>   %%\n\n"
        "```md\n%%\nLiteral code example\n%%\n```\n\n"
        "| - | - |\n| visible table | value |\n\nVisible after.\n"
    )
    source_path.write_bytes(source.encode("utf-8"))
    output = md_to_docx(round_trip_runtime, source_path, tmp_path / "comment-output")
    reopened = Document(str(output))
    visible = "\n".join(element.text or "" for element in reopened.element.iter(qn("w:t")))
    assert "Hidden" not in visible and "secret" not in visible
    assert "Visible before." in visible and "Visible after." in visible
    assert "Literal code example" in visible and "%%" in visible
    assert len(reopened.tables) == 1
    assert [[cell.text for cell in row.cells] for row in reopened.tables[0].rows] == [["visible table", "value"]]
    assert source_path.read_bytes() == source.encode("utf-8")


@pytest.mark.parametrize("preserve", [False, True])
def test_docx_note_formatting_follows_request_policy(round_trip_runtime: Any, tmp_path: Path, preserve: bool) -> None:
    source_path = tmp_path / "note-policy.md"
    source_path.write_text(
        "Body **bold**[^foot] and *italic*[^endnote:tail].\n\n"
        "[^foot]: Foot **bold** and *italic* with `` `code` ``.\n"
        "[^endnote:tail]: End **bold** and *italic* with `` `code` ``.\n",
        encoding="utf-8",
    )
    output = md_to_docx(round_trip_runtime, source_path, tmp_path / "note-docx")
    markdown = docx_to_md(
        round_trip_runtime, output, tmp_path / "note-markdown", options={"preserve_formatting": preserve}
    )
    for domain in ["Foot", "End"]:
        expected = (
            f"{domain} **bold** and *italic* with `` `code` ``."
            if preserve
            else rf"{domain} bold and italic with \`code\`."
        )
        assert expected in markdown


def test_figure_captioned_multi_image_table_round_trips_as_native_table(
    round_trip_runtime: Any,
    tmp_path: Path,
) -> None:
    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNUSFjAwMDAxAAGAA0qASTlOPBgAAAAAElFTkSuQmCC"
    )
    (tmp_path / "a.png").write_bytes(png)
    (tmp_path / "b.png").write_bytes(png)
    source_path = tmp_path / "composite.md"
    source = "Figure: Composite ^composite\n\n| A | B |\n|---|---|\n| ![a](a.png) | ![b](b.png) |\n"
    source_path.write_text(source, encoding="utf-8")
    output = md_to_docx(
        round_trip_runtime,
        source_path,
        tmp_path / "docx-output",
        request_id="caption-cross-type",
    )

    reopened = Document(str(output))
    recovery = DocxSemanticsV3Recovery.load(output, reopened)
    body = recovery.logical_body_elements(reopened)
    table = next(item for item in body if item.tag == qn("w:tbl"))
    caption = recovery.caption_for_object(table)
    assert caption is not None
    assert (caption.kind, caption.source_id, caption.title, caption.cached_number) == (
        "figure",
        "composite",
        "Composite",
        "1",
    )
    assert "SEQ DW_F_" in caption.caption_element.xml
    assert len(list(table.iter(qn("w:drawing")))) == 2
    assert [item.tag for item in body[:2]] == [qn("w:tbl"), qn("w:p")]

    markdown = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "markdown-output",
        request_id="caption-cross-type-reverse",
        options={"to_md_keep_images": True, "to_md_enable_ocr": False},
        preserve_numbering=False,
    )
    declaration = markdown.index("Figure: Composite ^composite")
    table_start = markdown.index("| A | B |")
    assert declaration < table_start
    assert markdown.count("![[docx-image_") == 2
    assert "| --- | --- |" in markdown


@pytest.mark.parametrize(
    ("image_source", "filename"),
    [
        ("![Illustration](<plot (1).png>)", "plot (1).png"),
        ('![Illustration](plot.png "chart (1)")', "plot.png"),
        ("![Illustration](plot.png)", "plot.png"),
        ('![Illustration](plot.png\n "author title")', "plot.png"),
        ("![Illustration][photo]\n\n[photo]: plot.png", "plot.png"),
        ("![Illustration][photo]\n\n%%\n[photo]: withheld.png\n%%\n\n[photo]: plot.png", "plot.png"),
        ("[![Illustration](plot.png)](https://example.invalid/figure)", "plot.png"),
    ],
)
def test_declared_figure_owns_its_image_through_the_shared_markdown_grammar(
    round_trip_runtime: Any, tmp_path: Path, image_source: str, filename: str
) -> None:
    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNUSFjAwMDAxAAGAA0qASTlOPBgAAAAAElFTkSuQmCC"
    )
    image = tmp_path / filename
    image.write_bytes(png)
    markdown = tmp_path / "figure.md"
    markdown.write_bytes(f"Figure: March ^chart\n\n{image_source}\n".encode())
    request = ConversionRequest(
        request_id="declared-figure-image-grammar",
        input_refs=[
            FileRef(
                path=str(markdown),
                format="markdown",
                category="document",
                input_kind="document",
                input_role="source",
                logical_path="figure.md",
                media_type="text/markdown",
            ),
            FileRef(
                path=str(image),
                format="png",
                category="image",
                input_kind="resource",
                input_role="linked_resource",
                logical_path=filename,
                media_type="image/png",
            ),
        ],
        target_format="docx",
        output_policy=OutputPolicy(output_dir=str(tmp_path / "word")),
        options={"markdown_extensions": {"input": MarkdownExtensions.obsidian().to_dict()}},
    )
    result = round_trip_runtime.execute(request)
    assert result.success, result.error
    output = Path(next(artifact.staging_path for artifact in result.artifacts if artifact.is_primary))
    document = Document(output)
    [paragraph] = document.element.xpath("//w:p[.//w:drawing]")
    caption = DocxSemanticsV3Recovery.load(output, document).caption_for_object(paragraph)
    assert caption is not None
    assert (caption.kind, caption.source_id, caption.title) == ("figure", "chart", "March")
    assert caption.object_elements == (paragraph,)
    [drawing] = paragraph.xpath(".//wp:inline")
    relationship = drawing.graphic.graphicData.pic.blipFill.blip.embed
    assert relationship is not None and document.part.related_parts[relationship].blob == png

    recovered = docx_to_md(round_trip_runtime, output, tmp_path / "recovered")
    if image_source.startswith("["):
        [hyperlink] = paragraph.xpath("./w:hyperlink[w:r/w:drawing]")
        assert document.part.rels[hyperlink.get(qn("r:id"))].target_ref == "https://example.invalid/figure"
        assert "Figure: March ^chart\n\n[![Illustration](" in recovered
        assert "](https://example.invalid/figure)" in recovered
    else:
        assert "Figure: March ^chart\n\n![Illustration](" in recovered


@pytest.mark.parametrize("separator,expected_breaks", [(" ", 0), ("  \n", 1)])
def test_inline_picture_round_trip_does_not_add_a_break(
    round_trip_runtime: Any, tmp_path: Path, separator: str, expected_breaks: int
) -> None:
    image = tmp_path / "photo.png"
    image.write_bytes(
        base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNUSFjAwMDAxAAGAA0qASTlOPBgAAAAAElFTkSuQmCC"
        )
    )
    markdown = tmp_path / "inline.md"
    markdown.write_bytes(f"Before ![Alt](photo.png){separator}after.\n".encode())
    output = md_to_docx(round_trip_runtime, markdown, tmp_path / "word")
    result = _run(
        round_trip_runtime,
        "recovered-inline-picture",
        output,
        source_format="docx",
        target_format="md",
        output_dir=tmp_path / "recovered",
        options={"image_link_style": "markdown_embed"},
    )
    recovered = _primary_path(result)
    recovered_text = recovered.read_text(encoding="utf-8")
    assert "Before ![Alt](" in recovered_text
    assert "after." in recovered_text
    repeated = md_to_docx(round_trip_runtime, recovered, tmp_path / "repeated")
    for path in (output, repeated):
        document = Document(path)
        [paragraph] = document.element.xpath("//w:p[w:r/w:drawing]")
        assert [item.text for item in paragraph.xpath("./w:r/w:t")] == (
            ["Before ", " after."] if not expected_breaks else ["Before ", "after."]
        )
        assert len(paragraph.xpath(".//w:br")) == expected_breaks


def test_quoted_multiline_sized_image_keeps_quote_on_word_round_trip(round_trip_runtime: Any, tmp_path: Path) -> None:
    image = tmp_path / "photo.png"
    image.write_bytes(
        base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNUSFjAwMDAxAAGAA0qASTlOPBgAAAAAElFTkSuQmCC"
        )
    )
    markdown = tmp_path / "quote.md"
    markdown.write_bytes(b"> ![Figure](photo.png\n> =20x10)\n>\n> quoted tail.\n")
    output = md_to_docx(round_trip_runtime, markdown, tmp_path / "word")
    document = Document(output)
    [picture] = document.inline_shapes
    assert (picture.width, picture.height) == (Inches(20 / 96), Inches(10 / 96))
    [image_paragraph] = document.element.xpath("//w:p[w:r/w:drawing]")
    [prose_paragraph] = document.element.xpath("//w:p[w:r/w:t = 'quoted tail.']")
    image_style = image_paragraph.xpath("./w:pPr/w:pStyle/@w:val")
    assert image_style and image_style == prose_paragraph.xpath("./w:pPr/w:pStyle/@w:val")
    recovered = docx_to_md(
        round_trip_runtime, output, tmp_path / "recovered", options={"image_link_style": "markdown_embed"}
    )
    assert "\n> ![Figure](" in recovered
    assert "\n> quoted tail." in recovered


def test_direct_number_suite_standalone_caption_round_trips_without_inventing_carrier(
    round_trip_runtime: Any,
    tmp_path: Path,
) -> None:
    source_path = tmp_path / "direct-standalone.md"
    source = (
        "Figure: Planned architecture ^Plan\n\n\n"
        "ordinary paragraph\n\n"
        "Table: Planned table\n\n\n"
        "second ordinary paragraph\n\n"
        "See @[[#^plan]], @[[#figure: planned architecture]], and @[[#table: planned table]].\n"
    )
    source_path.write_text(source, encoding="utf-8")

    output = md_to_docx(
        round_trip_runtime,
        source_path,
        tmp_path / "direct-standalone-docx",
        request_id="direct-number-suite-standalone",
    )

    reopened = Document(str(output))
    recovery = DocxSemanticsV3Recovery.load(output, reopened)
    assert [(item.kind, item.source_id, item.title, item.cached_number) for item in recovery.recovered_captions] == [
        ("figure", "Plan", "Planned architecture", "1"),
        ("table", None, "Planned table", "1"),
    ]
    assert all(item.object_elements == () for item in recovery.recovered_captions)
    instructions = [item.text or "" for item in reopened.element.iter(qn("w:instrText"))]
    assert any("SEQ DW_F_" in item for item in instructions)
    assert any("SEQ DW_T_" in item for item in instructions)
    # Both the block-ID and title references resolve to the addressable Figure;
    # the ID-less Table reference remains a soft reference.
    references = [item for item in instructions if " REF " in item]
    assert len(references) == 2
    assert references[0] == references[1]

    markdown = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "direct-standalone-md",
        request_id="direct-number-suite-standalone-reverse",
        preserve_numbering=False,
    )
    assert "Figure: Planned architecture ^Plan" in markdown
    assert "ordinary paragraph" in markdown
    assert "Table: Planned table" in markdown
    assert "second ordinary paragraph" in markdown
    assert "@[[#^plan]]" in markdown
    assert "@[[#figure: planned architecture]]" in markdown
    assert "@[[#table: planned table]]" in markdown
    assert "![image omitted]()" not in markdown


def test_direct_number_suite_id_only_and_authored_aliases_round_trip(
    round_trip_runtime: Any,
    tmp_path: Path,
) -> None:
    source_path = tmp_path / "direct-number-suite-edge.md"
    source = (
        "Equation: ^energy\n\n"
        "Code: ^snippet\n\n"
        "Figure: Planned ^plan\n\n"
        "See @[[#^energy]], @[[#^snippet]], @[[#^plan|  Friendly label  ]], "
        "@[[#^plan|A|B]], and @[[#^plan|   ]].\n"
    )
    source_path.write_text(source, encoding="utf-8")

    output = md_to_docx(
        round_trip_runtime,
        source_path,
        tmp_path / "direct-number-suite-edge-docx",
        request_id="direct-number-suite-edge",
    )

    reopened = Document(str(output))
    recovery = DocxSemanticsV3Recovery.load(output, reopened)
    captions = [(item.kind, item.source_id, item.title) for item in recovery.recovered_captions]
    assert ("equation", "energy", "") in captions
    assert ("code_block", "snippet", "") in captions
    assert ("figure", "plan", "Planned") in captions

    markdown = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "direct-number-suite-edge-md",
        request_id="direct-number-suite-edge-reverse",
        preserve_numbering=False,
    )
    assert "Equation: ^energy" in markdown
    assert "Code: ^snippet" in markdown
    assert "@[[#^energy]]" in markdown
    assert "@[[#^snippet]]" in markdown
    assert "@[[#^plan|  Friendly label  ]]" in markdown
    assert "@[[#^plan|A|B]]" in markdown
    assert "@[[#^plan|   ]]" in markdown


@pytest.mark.parametrize("render_mode", ["text", "word_native"])
def test_direct_number_suite_heading_references_follow_selected_numbering_scheme(
    round_trip_runtime: Any,
    native_round_trip_runtime: Any,
    tmp_path: Path,
    render_mode: str,
) -> None:
    source_path = tmp_path / f"heading-reference-{render_mode}.md"
    source_path.write_text(
        "# Alpha ^alpha\n\n## Beta ^beta\n\nSee @[[#^alpha]] and @[[#^beta]].\n",
        encoding="utf-8",
    )
    round_trip_runtime = native_round_trip_runtime if render_mode == "word_native" else round_trip_runtime

    output = md_to_docx(
        round_trip_runtime,
        source_path,
        tmp_path / f"heading-reference-{render_mode}-docx",
        request_id=f"heading-reference-{render_mode}",
        options={
            "add_numbering": True,
            "numbering_scheme": "gongwen_standard",
            "heading_numbering_render_mode": render_mode,
        },
    )

    reopened = Document(str(output))
    recovery = DocxSemanticsV3Recovery.load(output, reopened)
    assert [item.cached_number for item in recovery.reference_occurrence_identities] == ["一、", "（一）"]

    markdown = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / f"heading-reference-{render_mode}-md",
        request_id=f"heading-reference-{render_mode}-reverse",
        preserve_numbering=False,
    )
    assert "@[[#^alpha]]" in markdown
    assert "@[[#^beta]]" in markdown


def test_direct_number_suite_unnumbered_heading_reference_uses_title_fallback(
    round_trip_runtime: Any,
    tmp_path: Path,
) -> None:
    source_path = tmp_path / "heading-reference-unnumbered.md"
    source_path.write_text("# Alpha ^alpha\n\nSee @[[#^alpha]].\n", encoding="utf-8")

    output = md_to_docx(
        round_trip_runtime,
        source_path,
        tmp_path / "heading-reference-unnumbered-docx",
        request_id="heading-reference-unnumbered",
        options={"add_numbering": False},
    )

    reopened = Document(str(output))
    recovery = DocxSemanticsV3Recovery.load(output, reopened)
    assert recovery.reference_occurrence_identities == ()
    assert len(recovery.soft_reference_identities) == 1

    markdown = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "heading-reference-unnumbered-md",
        request_id="heading-reference-unnumbered-reverse",
        preserve_numbering=False,
    )
    assert "@[[#^alpha]]" in markdown


def test_number_suite_reference_inside_table_cell_round_trips_as_reference(
    round_trip_runtime: Any,
    tmp_path: Path,
) -> None:
    source_path = tmp_path / "table-cell-reference.md"
    source = (
        "Table: Matrix ^matrix\n\n"
        "| Value |\n"
        "| --- |\n"
        "| A |\n\n"
        "| Ref |\n"
        "| --- |\n"
        "| @[[#^matrix]] |\n\n"
        "Outside @[[#^matrix]].\n"
    )
    source_path.write_text(source, encoding="utf-8")

    output = md_to_docx(
        round_trip_runtime,
        source_path,
        tmp_path / "table-cell-reference-docx",
        request_id="table-cell-reference",
    )

    reopened = Document(str(output))
    instructions = [item.text or "" for item in reopened.element.iter(qn("w:instrText"))]
    assert sum(" REF " in item for item in instructions) == 2

    markdown = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "table-cell-reference-md",
        request_id="table-cell-reference-reverse",
        preserve_numbering=False,
    )
    assert "| @[[#^matrix]] |" in markdown
    assert "Outside @[[#^matrix]]." in markdown
    assert markdown.count("@[[#^matrix]]") == 2


def test_exact_two_figure_captioned_multi_image_table_round_trips_with_short_target_range(
    round_trip_runtime: Any,
    tmp_path: Path,
) -> None:
    neutral, plan = _write_exact_two_composite_pair(tmp_path)
    refs = (
        FileRef(
            path=str(neutral),
            format="markdown",
            category="document",
            size_bytes=neutral.stat().st_size,
            input_kind="document",
            input_role="neutral_document",
            logical_path="document.json",
            media_type=RESOLVED_DOCUMENT_MEDIA_TYPE,
        ),
        FileRef(
            path=str(plan),
            format="json",
            category="resource",
            size_bytes=plan.stat().st_size,
            input_kind="resource",
            input_role="numbering_export_plan",
            logical_path="numbering-plan.json",
            media_type=NUMBERING_EXPORT_PLAN_MEDIA_TYPE,
        ),
    )
    result = round_trip_runtime.execute(
        ConversionRequest(
            request_id="caption-cross-type-exact-two",
            input_refs=list(refs),
            target_format="docx",
            options={"locale": "en_US", "heading_merge_mode": "never"},
            output_policy=OutputPolicy(output_dir=str(tmp_path / "exact-two")),
        )
    )
    assert result.success, result.error
    [primary] = [artifact for artifact in result.artifacts if artifact.kind == "primary"]
    output = Path(primary.staging_path)

    reopened = Document(str(output))
    recovery = ResolvedNumberingV4Recovery.load_if_present(output, reopened)
    assert recovery is not None
    body = recovery.logical_body_elements(reopened)
    table = next(item for item in body if item.tag == qn("w:tbl"))
    caption = recovery.caption_for_object(table)
    assert caption is not None
    assert (caption.kind, caption.source_id, caption.title, caption.cached_number) == (
        "figure",
        "composite",
        "Composite",
        "1",
    )
    assert "SEQ DW_F_" in caption.caption_element.xml
    instructions = [item.text or "" for item in reopened.element.iter(qn("w:instrText"))]
    assert any(" REF " in item for item in instructions)
    assert not any("SEQ DW_T_" in item for item in instructions)
    assert len(list(table.iter(qn("w:drawing")))) == 2
    assert [item.tag for item in body[:2]] == [qn("w:tbl"), qn("w:p")]

    markdown = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "exact-two-reverse",
        request_id="caption-cross-type-exact-two-reverse",
        options={"to_md_keep_images": True, "to_md_enable_ocr": False},
        preserve_numbering=False,
    )
    assert markdown.index("Figure: Composite ^composite") < markdown.index("| A | B |")
    assert markdown.count("![[") == 2
    assert "| --- | --- |" in markdown
    assert "@[[#^composite]]" in markdown


def _write_exact_two_composite_pair(tmp_path: Path) -> tuple[Path, Path]:
    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEklEQVR4nGNUSFjAwMDAxAAGAA0qASTlOPBgAAAAAElFTkSuQmCC"
    )
    source = (
        "Figure: Composite\n^composite\n| A | B |\n|---|---|\n| ![[a.png]] | ![[b.png]] |\n\nSee @[[#^composite]].\n"
    )
    declaration = "Figure: Composite"
    target = ResolvedDocumentTarget(
        source_start=0,
        source_end=len(declaration),
        source_slice_sha256=hashlib.sha256(declaration.encode()).hexdigest(),
        kind="figure",
        target_id="composite",
        heading_level=None,
        authored_text="Composite",
    )
    resources: list[ResolvedEmbeddedResource] = []
    occurrences: list[ResolvedResourceOccurrence] = []
    for index, name in enumerate(("a.png", "b.png"), start=1):
        token = f"![[{name}]]"
        start = source.index(token)
        resource_id = f"image-{index}"
        resources.append(
            ResolvedEmbeddedResource(
                resource_id=resource_id,
                role="linked_resource",
                media_type="image/png",
                size_bytes=len(png),
                sha256=hashlib.sha256(png).hexdigest(),
                content=png,
            )
        )
        occurrences.append(
            ResolvedResourceOccurrence(
                source_start=start,
                source_end=start + len(token),
                source_slice_sha256=hashlib.sha256(token.encode()).hexdigest(),
                authored_token=token,
                authored_locator=name,
                resource_id=resource_id,
            )
        )
    materialization = CaptionMaterialization(
        type="simple_seq",
        counter="Figure",
        number_format="arabic_half",
        sequence_action="reset_to_start",
        start_value=1,
        chapter_heading_level=None,
        chapter_heading_style=None,
        chapter_separator=None,
        restart_heading_level=None,
        restart_heading_style=None,
        chapter_cached_number=None,
        sequence_cached_number="1",
        localized_label="Figure",
        label_separator=" ",
    )
    numbering_plan = ResolvedNumberingPlan(
        heading_definitions=(),
        heading_instances=(),
        targets=(
            NumberingTarget(
                source_start=target.source_start,
                source_end=target.source_end,
                kind="figure",
                enabled=True,
                target_id="composite",
                derived_number="1",
                materialization=materialization,
            ),
        ),
    )
    plan_body = json.loads(json.dumps(asdict(numbering_plan)))
    plan_sha256 = hashlib.sha256(canonicalize_numbering_plan(plan_body)).hexdigest()
    reference_token = "@[[#^composite]]"
    reference_start = source.index(reference_token)
    reference = ResolvedReference(
        source_start=reference_start,
        source_end=reference_start + len(reference_token),
        source_slice_sha256=hashlib.sha256(reference_token.encode()).hexdigest(),
        authored_token=reference_token,
        target_source_start=target.source_start,
        target_source_end=target.source_end,
        target_kind="figure",
        target_id="composite",
        cached_number="1",
        alias=None,
    )
    document = ResolvedDocument(source, (target,), (reference,), tuple(occurrences), (), tuple(resources))
    document_body = asdict(document)
    for resource in document_body["resources"]:
        content = resource.pop("content")
        resource["content_base64"] = base64.b64encode(content).decode("ascii")
    source_sha256 = hashlib.sha256(source.encode()).hexdigest()
    neutral_payload = {
        "$schema": "urn:docwen:schema:resolved-document:v1",
        "schema": "docwen.resolved_document.v1",
        "input_id": "caption-cross-type",
        "source_sha256": source_sha256,
        "plan_sha256": plan_sha256,
        "document": document_body,
    }
    plan_payload = {
        "$schema": "urn:docwen:schema:numbering-export-plan:v1",
        "schema": "docwen.numbering_export_plan.v1",
        "input_id": "caption-cross-type",
        "source_sha256": source_sha256,
        "plan_sha256": plan_sha256,
        "plan": plan_body,
    }
    neutral = tmp_path / "composite-neutral.json"
    plan = tmp_path / "composite-plan.json"
    neutral.write_text(json.dumps(neutral_payload, separators=(",", ":")), encoding="utf-8")
    plan.write_text(json.dumps(plan_payload, separators=(",", ":")), encoding="utf-8")
    return neutral, plan
