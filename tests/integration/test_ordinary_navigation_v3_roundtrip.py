"""Heading navigation must not alter frozen v3 anchor/reference recovery."""

from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml.ns import qn

from docwen_core.docx_semantics_v3 import ANCHOR_TAG_PREFIX, SOFT_REFERENCE_MAP_NAMESPACE, TARGET_MAP_NAMESPACE
from tests.integration._round_trip_helper import docx_to_md, md_to_docx

pytestmark = pytest.mark.integration


def test_ordinary_navigation_coexists_with_frozen_v3_recovery(tmp_path: Path, round_trip_runtime) -> None:
    source = tmp_path / "mixed-navigation.md"
    original = (
        b"[Jump](#intro) and [[#Other|Other jump]].\n\n"
        b"# Intro ^intro\n\n# Other\n\nPlain block ^raw\n\n"
        b"Frozen @[[#^intro|Intro]] and @[[#Other|Other]].\n\n"
        b"Ordinary [[#^raw|Raw block]].\n"
    )
    source.write_bytes(original)
    output = md_to_docx(round_trip_runtime, source, tmp_path / "forward")
    with ZipFile(output) as package:
        document_xml = package.read("word/document.xml").decode()
        package_text = b"\n".join(package.read(name) for name in package.namelist()).decode(errors="ignore")
    assert 'w:anchor="DWNav_' in document_xml
    assert ANCHOR_TAG_PREFIX in document_xml
    assert TARGET_MAP_NAMESPACE in package_text
    assert SOFT_REFERENCE_MAP_NAMESPACE in package_text
    assert " REF DW_T_" not in document_xml
    assert "SEQ " not in document_xml

    recovered = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "reverse",
        options={"to_md_keep_images": False, "to_md_enable_ocr": False},
    )
    assert "[Jump](#intro)" in recovered
    assert "[Other jump](#Other)" in recovered
    assert "# Intro ^intro" in recovered
    assert "Plain block ^raw" in recovered
    assert "@[[#^intro|Intro]]" in recovered
    assert "@[[#Other|Other]]" in recovered
    assert "docwen-navigation:" not in recovered
    assert source.read_bytes() == original


def test_embedded_provenance_guard_preserves_original_root_anchor_recovery(tmp_path: Path, round_trip_runtime) -> None:
    source = tmp_path / "root.md"
    child = tmp_path / "child.md"
    child_bytes = b"# Embedded\n\nChild body.\n"
    child.write_bytes(child_bytes)
    original = b"[Child](#embedded) and [Root](#root).\n\n# Root ^root\n\nPlain root ^plain-root\n\n![[child.md]]\n\nFrozen @[[#^root|Root]].\n"
    source.write_bytes(original)
    output = md_to_docx(round_trip_runtime, source, tmp_path / "forward")
    with ZipFile(output) as package:
        document_xml = package.read("word/document.xml").decode()
    assert 'w:anchor="DWNav_' not in document_xml
    assert ANCHOR_TAG_PREFIX in document_xml
    recovered = docx_to_md(
        round_trip_runtime,
        output,
        tmp_path / "reverse",
        options={"to_md_keep_images": False, "to_md_enable_ocr": False},
    )
    assert "# Root ^root" in recovered
    assert "Plain root ^plain-root" in recovered
    assert "@[[#^root|Root]]" in recovered
    assert "Child body." in recovered
    assert "docwen-navigation:" not in recovered
    assert source.read_bytes() == original
    assert child.read_bytes() == child_bytes


def test_ordinary_navigation_survives_native_numbering_review(tmp_path: Path) -> None:
    from docwen_bundle.runtime_factory import create_runtime_port
    from docwen_runtime.config import ConfigLoader

    config = ConfigLoader(user_dir=tmp_path / "configs")
    assert config.set_value("template_fill.gongwen_numbering_comments", True)
    runtime = create_runtime_port(config_loader=config)
    source = tmp_path / "reviewed.md"
    original = b"[Jump](#intro)\n\n# Intro\n"
    source.write_bytes(original)
    output = md_to_docx(
        runtime,
        source,
        tmp_path / "forward",
        options={"add_numbering": True, "heading_numbering_render_mode": "word_native"},
    )
    document = Document(str(output))
    [link] = [node for node in document.element.iter(qn("w:hyperlink")) if node.get(qn("w:anchor"))]
    assert link.get(qn("w:anchor")).startswith("DWNav_")
    heading = next(paragraph for paragraph in document.paragraphs if paragraph.text == "Intro")
    assert list(heading._p.iter(qn("w:commentRangeStart")))
    assert len(document.comments) == 1

    recovered = docx_to_md(
        runtime,
        output,
        tmp_path / "reverse",
        options={"to_md_keep_images": False, "to_md_enable_ocr": False},
    )
    assert "[Jump](#intro)" in recovered
    assert source.read_bytes() == original


@pytest.mark.parametrize("render_mode", ["text", "word_native"])
def test_added_numbering_preserves_the_authored_heading_navigation(
    render_mode: str, tmp_path: Path, round_trip_runtime
) -> None:
    source = tmp_path / "numbered-links.md"
    original = (
        b"[Explicit](#some-id) [Implicit](#overview) [Plain](#plain-title) "
        b"[Ambiguous](#repeated) [Missing](#no-target) [Numbered](#1-overview) "
        b"[Handwritten](#2024report) [Stripped](#report)\n\n"
        b"# Overview {#some-id}\n\n# **Plain title**\n\n# Repeated\n\n# Repeated\n\n# 2024Report\n"
    )
    source.write_bytes(original)
    output = md_to_docx(
        round_trip_runtime,
        source,
        tmp_path / "forward",
        options={
            "add_numbering": True,
            "heading_numbering_render_mode": render_mode,
            "markdown_extensions": {"input": {"captions_references": False}},
        },
    )
    document = Document(str(output))
    headings = {
        mark.get(qn("w:name")): paragraph.text
        for paragraph in document.paragraphs
        for mark in paragraph._p.iter(qn("w:bookmarkStart"))
    }
    actual = {
        "".join(text.text or "" for text in link.iter(qn("w:t"))): headings[link.get(qn("w:anchor"))]
        for link in document.element.iter(qn("w:hyperlink"))
        if link.get(qn("w:anchor"))
    }
    expected = {"Explicit": "Overview", "Implicit": "Overview", "Plain": "Plain title", "Handwritten": "2024Report"}
    if render_mode == "text":
        expected = {
            "Explicit": "1 Overview",
            "Implicit": "1 Overview",
            "Plain": "2 Plain title",
            "Handwritten": "5 2024Report",
        }
    assert actual == expected
    assert all(label in document.paragraphs[0].text for label in ("Ambiguous", "Missing", "Numbered", "Stripped"))
    assert source.read_bytes() == original


@pytest.mark.parametrize(
    ("add_numbering", "render_mode", "remove_numbering", "heading_texts"),
    [
        (True, "word_native", False, ["Overview", "Overview", "Appendix"]),
        (True, "text", True, ["1 Overview", "2 Overview", "3 Appendix"]),
        (False, "text", True, ["Overview", "Overview", "Appendix"]),
    ],
)
def test_replacing_existing_numbering_preserves_authored_aliases_and_ambiguity(
    tmp_path: Path,
    round_trip_runtime,
    add_numbering: bool,
    render_mode: str,
    remove_numbering: bool,
    heading_texts: list[str],
) -> None:
    source = tmp_path / "existing-numbers.md"
    original = (
        b"[As authored](#2-overview) [Explicit](#selected) [Ambiguous](#overview) "
        b"[Original appendix](#7-appendix) [Cleaned appendix](#appendix)\n\n"
        b"# 2. Overview {#selected}\n\n# Overview\n\n# 7. Appendix\n"
    )
    source.write_bytes(original)
    output = md_to_docx(
        round_trip_runtime,
        source,
        tmp_path / "forward",
        options={
            "add_numbering": add_numbering,
            "heading_numbering_render_mode": render_mode,
            "remove_numbering": remove_numbering,
            "markdown_extensions": {"input": {"captions_references": False}},
        },
    )
    document = Document(str(output))
    first, second, appendix = document.paragraphs[-3:]
    assert [first.text, second.text, appendix.text] == heading_texts
    [first_bookmark] = list(first._p.iter(qn("w:bookmarkStart")))
    assert not list(second._p.iter(qn("w:bookmarkStart")))
    [appendix_bookmark] = list(appendix._p.iter(qn("w:bookmarkStart")))
    actual = {
        "".join(text.text or "" for text in link.iter(qn("w:t"))): link.get(qn("w:anchor"))
        for link in document.element.iter(qn("w:hyperlink"))
    }
    assert actual == {
        "As authored": first_bookmark.get(qn("w:name")),
        "Explicit": first_bookmark.get(qn("w:name")),
        "Original appendix": appendix_bookmark.get(qn("w:name")),
        "Cleaned appendix": appendix_bookmark.get(qn("w:name")),
    }
    assert "Ambiguous" in document.paragraphs[0].text
    assert "DWNUM" not in document.element.xml
    assert source.read_bytes() == original


def test_inline_math_contributes_to_the_heading_navigation_title(tmp_path: Path, round_trip_runtime) -> None:
    source = tmp_path / "formula-title.md"
    source.write_text(
        "[Slug](#project-x2) and [[#Project x^2|Exact]] and [Partial](#project)\n\n# Project $x^2$\n", encoding="utf-8"
    )
    output = md_to_docx(round_trip_runtime, source, tmp_path / "forward")
    document = Document(str(output))
    heading = document.paragraphs[-1]
    [bookmark] = list(heading._p.iter(qn("w:bookmarkStart")))
    assert list(heading._p.iter(qn("m:oMath")))
    links = list(document.element.iter(qn("w:hyperlink")))
    assert ["".join(text.text or "" for text in link.iter(qn("w:t"))) for link in links] == ["Slug", "Exact"]
    assert {link.get(qn("w:anchor")) for link in links} == {bookmark.get(qn("w:name"))}
    assert "Partial" in document.paragraphs[0].text


@pytest.mark.parametrize("tamper", ["hint", "anchor", "duplicate_heading"])
def test_untrusted_navigation_changes_import_as_plain_text(tmp_path: Path, round_trip_runtime, tamper: str) -> None:
    source = tmp_path / "navigation.md"
    source.write_text("[Jump](#intro)\n\n# Intro\n", encoding="utf-8")
    output = md_to_docx(round_trip_runtime, source, tmp_path / "forward")
    document = Document(str(output))
    link = next(node for node in document.element.iter(qn("w:hyperlink")) if node.get(qn("w:anchor")))
    if tamper == "hint":
        link.set(qn("w:tooltip"), "#Wrong")
    elif tamper == "anchor":
        link.set(qn("w:anchor"), "DWNav_" + "0" * 32)
    else:
        document.add_heading("Intro", level=1)
    modified = tmp_path / "modified.docx"
    document.save(str(modified))
    recovered = docx_to_md(
        round_trip_runtime,
        modified,
        tmp_path / "reverse",
        options={"to_md_keep_images": False, "to_md_enable_ocr": False},
    )
    assert "Jump" in recovered
    assert "[Jump](" not in recovered
    assert "DWNav_" not in recovered
    assert "docwen-navigation:" not in recovered
