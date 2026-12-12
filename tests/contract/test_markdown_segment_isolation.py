"""Cross-segment evidence, binding, and DOCX re-open checks."""

from dataclasses import replace
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml.ns import qn

from docwen_core.docx_semantics_v3 import DocxSemanticsV3Recovery
from docwen_core.markdown_analysis import BINDING_SCHEMA, MarkdownAnalysisError, decode_source
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest, OutputPolicy
from docwen_core.models.result import DiagnosticRange
from docwen_plugin_document.to_markdown.converter import DocxToMarkdownConverter
from docwen_plugin_markdown.to_docx import segments
from docwen_plugin_markdown.to_docx.analysis import analyze_markdown
from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter
from docwen_plugin_markdown.to_docx.segments import SegmentError, shielded_range, validate_segments
from docwen_runtime.config.document_styles import build_document_style_catalog
from tests.support.cancellation import FakeCancellationTokenView
from tests.support.config import FakeConfigView
from tests.support.execution import FakeExecutionContext
from tests.support.logging import FakePluginLogger
from tests.support.progress import FakeProgressSink
from tests.support.workspace import FakeWorkspaceHandle

pytestmark = pytest.mark.contract
DIALECT = MarkdownExtensions()


def _source(*parts: str):
    text = "\n\n".join(parts)
    spans = []
    offset = 0
    for i, part in enumerate(parts, 1):
        spans.append(
            {
                "id": f"s{i}",
                "range": {"start": offset, "end": offset + len(part)},
                "sha256": sha256(part.encode()).hexdigest(),
            }
        )
        offset += len(part) + 2
    return decode_source(text.encode(), input_id="md", sha256=sha256(text.encode()).hexdigest(), source_segments=spans)


def test_conflicting_id_reports_both_original_ranges():
    source = _source("# 标题💡 ^same", "\ufeff---\r\na: 1\r\n---\r\nBody ^same")
    with pytest.raises(SegmentError, match="segment_duplicate_source_id") as exc:
        validate_segments(source, DIALECT)
    assert [part for part, _, _ in exc.value.locations] == ["s1", "s2"]
    assert [source.text[a:b] for _, a, b in exc.value.locations] == ["^same", "^same"]


def test_independent_tag_uniqueness(monkeypatch):
    derive = segments.derive_anchor_identity_v3

    def collision(kind, source_id):
        return replace(derive(kind, source_id), tag=derive(kind, "same").tag)

    monkeypatch.setattr(segments, "derive_anchor_identity_v3", collision)
    with pytest.raises(SegmentError, match="segment_duplicate_tag") as exc:
        validate_segments(_source("Text ^first", "Text ^second"), DIALECT)
    assert exc.value.locations == (("s1", 5, 11), ("s2", 18, 25))


@pytest.mark.parametrize("opening", ["~~~", "   ~~~~", "- ~~~"])
def test_unsafe_eof_rejected_before_visible_output(opening):
    source = _source("first", opening + "\r\n  literal", "", "# next\n\n![img](i.png)")
    with pytest.raises(SegmentError, match="segment_unclosed_fence") as exc:
        validate_segments(source, DIALECT)
    ((part, start, end),) = exc.value.locations
    assert part == "s2" and source.text[start:end] == opening.lstrip(" -")


def test_global_diagnostic_and_shielded_resource_mapping():
    source = _source("💡", "Text ^bad_id")
    plan = validate_segments(source, DIALECT)[1]
    diagnostic = plan.analysis.diagnostics[0]
    assert diagnostic["source"] == source.source.to_dict()
    assert diagnostic["range"] == {"start": 8, "end": 15}
    text = "Text ^id\n\n![img](i.png)"
    plan = validate_segments(_source("first", text), DIALECT)[1]
    span = shielded_range(plan, DiagnosticRange(text.index("!"), len(text)))
    assert plan.shielded_source[span.start : span.end] == "![img](i.png)"
    with pytest.raises(MarkdownAnalysisError, match="shielded_resource_overlap"):
        shielded_range(plan, DiagnosticRange(4, 8))


def _context(path: Path, target: str, options: dict):
    staging = path.parent / ("staging-" + target)
    staging.mkdir()
    ref = FileRef(path=str(path), format="markdown" if target == "docx" else "docx", category="document")
    return FakeExecutionContext(
        ConversionRequest(
            request_id="segments-" + target,
            input_refs=[ref],
            target_format=target,
            options=options,
            output_policy=OutputPolicy(),
        ),
        FakeWorkspaceHandle(str(path), str(staging), (ref,)),
        FakeConfigView(),
        FakeProgressSink(),
        FakeCancellationTokenView(),
        FakePluginLogger(),
        document_style_catalog=build_document_style_catalog(
            {}, locales_dir=Path(__file__).resolve().parents[2] / "i18n/locales"
        ),
    )


def _read(path: Path):
    context = _context(
        path, "md", {"markdown_extensions": {"output": {"typed_endnotes": True, "captions_references": True}}}
    )
    result = DocxToMarkdownConverter().convert(context)
    assert result.success, result.error
    return Path(result.artifacts[0].staging_path).read_bytes().decode()


def _write(path: Path, *parts: str, captions: bool = False):
    source = _source(*parts)
    doc = Document()
    doc.add_paragraph("{{body}}")
    stream = BytesIO()
    doc.save(stream)
    template = stream.getvalue()
    options = {
        "template_name": "template.docx." + "a" * 64,
        "markdown_extensions": {"input": {"typed_endnotes": True, "captions_references": captions}},
        "add_numbering": False,
        "remove_numbering": False,
    }
    original = path.with_suffix(".md")
    original.write_bytes(source.text.encode())
    context = _context(original, "docx", options)
    analysis = analyze_markdown(source, options=options, config=context.config, template_bytes=template)
    assert not analysis.requests
    ref = context.request.input_refs[0]
    ref.logical_path = "source.md"
    ref.metadata.update(
        markdown_source=source,
        markdown_analysis=analysis,
        markdown_analysis_sha256=analysis.sha256,
        markdown_template_bytes=template,
    )
    ref.metadata["markdown_bindings"] = {
        "schema": BINDING_SCHEMA,
        "source": source.source.to_dict(),
        "analysis_sha256": analysis.sha256,
        "items": [],
    }
    result = MdToDocxConverter().convert(context)
    assert result.success, result.error
    path.write_bytes(Path(result.artifacts[0].staging_path).read_bytes())
    return result.diagnostics


def test_real_segment_navigation_and_notes(tmp_path):
    path = tmp_path / "segments.docx"

    def part(name):
        return f"# Overview {{#explicit}}\n\n[[#Overview|Wiki]] [MD](#overview) [ID](#explicit) [^1] [^1] [^endnote:1]\n\n[^1]: foot-{name}\n\n[^endnote:1]: end-{name}\n"

    diagnostics = _write(
        path,
        part("alpha") + "\n# First Only\n\nBody ^ordinary",
        part("beta") + "\n[Missing](#first-only) [[#^ordinary|Block]]",
    )
    doc = Document(path)
    root = doc._element
    anchors = [link.get(qn("w:anchor")) for link in root.iter(qn("w:hyperlink"))]
    bookmarks = [
        b.get(qn("w:name")) for b in root.iter(qn("w:bookmarkStart")) if b.get(qn("w:name")).startswith("DWNav_")
    ]
    assert len(set(bookmarks)) == len(bookmarks) == 2
    assert anchors == [bookmarks[0]] * 3 + [bookmarks[1]] * 3
    assert "docwen.markdown.navigation.unresolved" in [item.code for item in diagnostics]
    assert "Missing Block" in "".join(p.text for p in doc.paragraphs)
    markdown = _read(path)
    for text in ("[^1]: foot-alpha", "[^2]: foot-beta", "[^endnote:1]: end-alpha", "[^endnote:2]: end-beta"):
        assert text in markdown
    fields = [node.text.split()[1] for node in root.iter(qn("w:instrText")) if "NOTEREF" in node.text]
    assert fields == ["_Note_footnote_1", "_Note_footnote_2"]
    with ZipFile(path) as package:
        for kind, expected in (("footnote", ["foot-alpha", "foot-beta"]), ("endnote", ["end-alpha", "end-beta"])):
            records = ET.fromstring(package.read("word/" + kind + "s.xml"))
            by_id = {r.get(qn("w:id")): "".join(t.text or "" for t in r.iter(qn("w:t"))).strip() for r in records}
            assert [by_id[r.get(qn("w:id"))] for r in root.iter(qn("w:" + kind + "Reference"))] == expected


@pytest.mark.parametrize("first", ["~~~txt\r\n💡\r\n~~~", "> ~~~\n> retained"])
def test_fences_reopen_with_original_boundaries(tmp_path, first):
    path = tmp_path / "fences.docx"
    final = "~~~last\r\nexact EOF"
    _write(path, first, "# Next\n\n" + final, "", "---\na: 1\n---\n")
    doc = Document(path)
    recovery = DocxSemanticsV3Recovery.load(path, doc)
    recovered = [block for p in recovery.logical_body_elements(doc) if (block := recovery.render_fenced_source(p))]
    assert recovered == [first, final]
    assert "Next" in [p.text for p in doc.paragraphs]
    markdown = _read(path)
    assert first in markdown and markdown.endswith(final)
    assert markdown.index(first) < markdown.index("Next") < markdown.index(final)


def test_notes_are_recovered_before_the_final_unclosed_fence(tmp_path):
    path = tmp_path / "note-eof.docx"
    final = "~~~last\nliteral"
    _write(path, "Text [^1]\n\n[^1]: before", final)
    markdown = _read(path)
    assert "[^1]: before" in markdown and markdown.endswith(final)


def test_unclosed_quoted_fence_is_separated_from_a_later_quote(tmp_path):
    path = tmp_path / "quotes.docx"
    first = "> ~~~\n> literal"
    _write(path, first, "> separate")
    markdown = _read(path)
    assert first + "\n\n> separate" in markdown


@pytest.mark.parametrize("suffixes", [("", ""), (" ^one", " ^two")])
def test_same_title_has_distinct_navigation_with_or_without_semantic_ids(tmp_path, suffixes):
    path = tmp_path / "same-title.docx"
    _write(path, *(f"# 概述{suffix}\n\n[[#概述|Wiki]] [MD](#概述)" for suffix in suffixes), captions=True)
    root = Document(path)._element
    bookmarks = [
        b.get(qn("w:name")) for b in root.iter(qn("w:bookmarkStart")) if b.get(qn("w:name")).startswith("DWNav_")
    ]
    assert len(set(bookmarks)) == len(bookmarks) == 2
    anchors = [link.get(qn("w:anchor")) for link in root.iter(qn("w:hyperlink"))]
    assert anchors == [bookmarks[0]] * 2 + [bookmarks[1]] * 2
    if suffixes[0]:
        markdown = _read(path)
        assert markdown.index("^one") < markdown.index("^two")


def test_same_link_in_separate_segments_reports_only_unresolved_occurrences(tmp_path):
    md = "[same](#one)"
    wiki = "[[#one|same]]"
    before = "# One\r\n\r\n" + md + " " + wiki
    after = "\ufeff---\r\ntitle: Second\r\n---\r\n> - 😀 \\* `" + md + "` [other](https://example.org) "
    repeated = md + " " + wiki + " " + md
    second = after + repeated
    diagnostics = _write(tmp_path / "links.docx", before, second)
    source = _source(before, second)
    warnings = [d for d in diagnostics if d.code == "docwen.markdown.navigation.unresolved"]
    cursor = len(before) + 2 + len(after)
    assert len(warnings) == 3
    for warning, token in zip(warnings, [md, wiki, md], strict=True):
        assert warning.source == source.source
        assert warning.range is not None and warning.range.start == cursor
        assert source.text[cursor : warning.range.end] == token
        cursor += len(token) + 1
