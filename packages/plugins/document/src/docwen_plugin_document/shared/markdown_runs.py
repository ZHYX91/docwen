"""Run segmentation and Markdown rendering for DOCX paragraphs.

Resolves hyperlink relationship targets, applies inline formatting,
and delegates note references to NoteExtractor.
"""

from __future__ import annotations

import re
from collections.abc import Callable
from itertools import pairwise
from typing import TYPE_CHECKING, Any

from docwen_core.docx_parsing.format_features import (
    DocxMarkdownSyntaxConfig,
    StyleDetectorConfig,
    detect_run_style_type,
)
from docwen_core.docx_parsing.style_properties import resolve_run_formatting
from docwen_core.docx_parsing.xml_ns import NS_W
from docwen_core.docx_semantics_v3 import resource_less_image_marker
from docwen_core.links import RESOURCELESS_IMAGE_CARRIER
from docwen_core.markdown_math import match_formula
from docwen_core.text.markdown_literal import escape_markdown_literal
from docwen_plugin_document.shared.word_metadata import run_metadata_is_valid

if TYPE_CHECKING:
    from docwen_plugin_document.shared.heading_navigation import HeadingNavigationIndex

# Gray fill colours treated as inline code shading.
_WPS_RUN_SHADING_GRAY_COLORS = frozenset(
    {
        "D9D9D9",
        "E7E6E6",
        "F2F2F2",
        "CCCCCC",
        "C0C0C0",
        "A6A6A6",
        "BFBFBF",
        "D0CECE",
    }
)


def resolve_run_style_type(run: Any, parent: Any, config: StyleDetectorConfig | None) -> str | None:
    """Resolve body and notes character styles through the document's styles part."""
    if not hasattr(parent, "part"):
        return None
    try:
        from docx.oxml import parse_xml
        from docx.oxml.text.run import CT_R
        from docx.text.run import Run
        from lxml.etree import tostring

        # ZIP-loaded notes can expose generic XML rather than a python-docx CT_R.
        typed_run = run if isinstance(run, CT_R) else parse_xml(tostring(run))
        if not isinstance(typed_run, CT_R):
            return None
        return detect_run_style_type(Run(typed_run, parent), config=config)
    except Exception:
        return None


def _apply_wrappers(text: str, wrappers: list[tuple[str, str]]) -> str:
    for prefix, suffix in wrappers:
        text = f"{prefix}{text}{suffix}"
    return text


class _RenderedRunPart(str):
    """Keep the actual run policy beside text until paragraph joining.

    Delimiter spelling alone cannot distinguish italic from bold, or literal
    text from code. Only fragments emitted with the same policy may coalesce.
    """

    raw_text: str
    wrappers: tuple[tuple[str, str], ...]
    inline_code: bool

    def __new__(cls, raw_text: str, wrappers: list[tuple[str, str]], *, inline_code: bool = False):
        body = _render_inline_code_span(raw_text) if inline_code else escape_markdown_literal(raw_text)
        part = super().__new__(cls, _apply_wrappers(body, wrappers))
        part.raw_text = raw_text
        part.wrappers = tuple(wrappers)
        part.inline_code = inline_code
        return part


class _RenderedMathPart(str):
    """Keep an explicit math fragment identifiable at Markdown join seams."""

    multiline_display: bool

    def __new__(cls, text: str, *, multiline_display: bool):
        part = super().__new__(cls, text)
        part.multiline_display = multiline_display
        return part


class _ResourceLessImagePart(str):
    """Keep a generated image carrier distinguishable from literal run text."""

    linked: bool

    def __new__(cls, *, linked: bool = False):
        part = super().__new__(cls, RESOURCELESS_IMAGE_CARRIER)
        part.linked = linked
        return part


def _join_paragraph_parts(parts: list[str]) -> str:
    carriers = [part for part in parts if isinstance(part, _ResourceLessImagePart) and part.linked]
    if not carriers:
        return join_markdown_parts(parts)
    remaining = [part for part in parts if not (isinstance(part, _ResourceLessImagePart) and part.linked)]
    text = join_markdown_parts(remaining).strip()
    return "\n\n".join([*carriers, text] if text else carriers)


def _join_math_parts(parts: list[str]) -> str:
    """Join final Markdown fragments with the authoritative math grammar.

    A required separator is visible whitespace. Literal/code fragments and
    formatting wrappers are already encoded, so their actual boundaries are
    checked rather than their unformatted source text.
    """
    joined: list[str] = []
    for part in parts:
        if not part:
            continue
        if isinstance(part, _RenderedMathPart) and joined:
            previous = joined[-1]
            if part.multiline_display and not previous.endswith("\n\n"):
                joined.append("\n\n")
            elif match_formula(previous + part, len(previous)) is None:
                joined.append(" ")
        if joined and isinstance(previous := joined[-1], _RenderedMathPart):
            formula = match_formula(previous + part, standalone=previous.multiline_display)
            if formula is None or formula["end"] != len(previous):
                joined.append("\n\n" if previous.multiline_display else " ")
        joined.append(part)
    return "".join(joined)


def _append_wrapped(parts: list[str], raw_text: str, wrappers: list[tuple[str, str]]) -> None:
    if parts:
        previous = parts[-1]
        if isinstance(previous, _RenderedRunPart) and not previous.inline_code and previous.wrappers == tuple(wrappers):
            parts[-1] = _RenderedRunPart(previous.raw_text + raw_text, wrappers)
            return
    parts.append(_RenderedRunPart(raw_text, wrappers))


def append_literal_run_text(parts: list[str], raw_text: str) -> None:
    """Join plain run fragments before encoding their possible Markdown syntax."""
    _append_wrapped(parts, raw_text, [])


_HTML_WRAPPERS = {
    "*": ("<em>", "</em>"),
    "_": ("<em>", "</em>"),
    "**": ("<strong>", "</strong>"),
    "__": ("<strong>", "</strong>"),
    "***": ("<strong><em>", "</em></strong>"),
    "___": ("<strong><em>", "</em></strong>"),
    "~~": ("<del>", "</del>"),
    "==": ("<mark>", "</mark>"),
    "^": ("<sup>", "</sup>"),
    "~": ("<sub>", "</sub>"),
}


def join_markdown_parts(parts: list[str]) -> str:
    """Keep configured markers where valid, using HTML at unsafe boundaries.

    Adjacent different emphasis runs, intraword underscores and formatted
    whitespace cannot always be represented by independent Markdown delimiter
    pairs. HTML is an equivalent syntax for these cases, without adding spaces
    to the document or changing the character formatting.
    """
    result: list[str] = []

    def visible(part: str) -> str:
        return part.raw_text if isinstance(part, _RenderedRunPart) else part

    def emphasis_boundary(part: str, *, first: bool) -> bool:
        if not isinstance(part, _RenderedRunPart) or not part.wrappers:
            return False
        marker = part.wrappers[-1][0 if first else 1]
        return bool(marker) and marker[0] in "*_"

    for index, part in enumerate(parts):
        if not isinstance(part, _RenderedRunPart) or not part.wrappers:
            result.append(part)
            continue
        raw = part.raw_text
        before = visible(parts[index - 1])[-1:] if index else ""
        after = visible(parts[index + 1])[:1] if index + 1 < len(parts) else ""
        unsafe = bool(raw) and (raw[0].isspace() or raw[-1].isspace())
        if any(prefix in {"^", "~"} for prefix, _ in part.wrappers) and any(char.isspace() for char in raw):
            unsafe = True
        if emphasis_boundary(part, first=True):
            marker = part.wrappers[-1][0]
            unsafe = unsafe or (
                bool(before and raw) and before.isalnum() and (marker.startswith("_") or not raw[0].isalnum())
            )
            unsafe = unsafe or (
                bool(after and raw) and after.isalnum() and (marker.startswith("_") or not raw[-1].isalnum())
            )
            unsafe = unsafe or (index > 0 and emphasis_boundary(parts[index - 1], first=False))
            unsafe = unsafe or (index + 1 < len(parts) and emphasis_boundary(parts[index + 1], first=True))
        if unsafe:
            wrappers = [_HTML_WRAPPERS.get(prefix, (prefix, suffix)) for prefix, suffix in part.wrappers]
            body = _render_inline_code_span(raw) if part.inline_code else escape_markdown_literal(raw)
            result.append(_apply_wrappers(body, wrappers))
        else:
            result.append(part)
    return _join_math_parts(result)


def _longest_backtick_run(text: str) -> int:
    longest = 0
    current = 0
    for character in text:
        if character == "`":
            current += 1
            longest = max(longest, current)
        else:
            current = 0
    return longest


def _render_inline_code_span(text: str) -> str:
    delimiter = "`" * max(1, _longest_backtick_run(text) + 1)
    needs_padding = (
        text.startswith("`")
        or text.endswith("`")
        or (text.startswith(" ") and text.endswith(" ") and bool(text.strip(" ")))
    )
    body = f" {text} " if needs_padding else text
    return f"{delimiter}{body}{delimiter}"


def _append_inline_code_wrapped(
    parts: list[str],
    raw_text: str,
    outer_wrappers: list[tuple[str, str]],
) -> None:
    if parts:
        previous = parts[-1]
        if (
            isinstance(previous, _RenderedRunPart)
            and previous.inline_code
            and previous.wrappers == tuple(outer_wrappers)
        ):
            parts[-1] = _RenderedRunPart(previous.raw_text + raw_text, outer_wrappers, inline_code=True)
            return
    parts.append(_RenderedRunPart(raw_text, outer_wrappers, inline_code=True))


def _marker_pair(kind: str, config: DocxMarkdownSyntaxConfig) -> tuple[str, str]:
    if kind == "bold":
        marker = "__" if config.bold == "underscore" else "**"
    else:
        marker = "_" if config.italic == "underscore" else "*"
    return marker, marker


def _extended_pair(kind: str, config: DocxMarkdownSyntaxConfig) -> tuple[str, str]:
    if kind == "strikethrough":
        return ("<del>", "</del>") if config.strikethrough == "html" else ("~~", "~~")
    if kind == "highlight":
        return ("<mark>", "</mark>") if config.highlight == "html" else ("==", "==")
    if kind == "superscript":
        return ("^", "^") if config.superscript == "extended" else ("<sup>", "</sup>")
    return ("~", "~") if config.subscript == "extended" else ("<sub>", "</sub>")


def _run_is_hidden(run: Any, parent: Any = None) -> bool:
    return resolve_run_formatting(run, parent).hidden


def _format_wrappers(
    *,
    has_shading: bool,
    has_highlight: bool,
    is_superscript: bool,
    is_subscript: bool,
    is_strikethrough: bool,
    is_underline: bool,
    is_bold: bool,
    is_italic: bool,
    syntax_config: DocxMarkdownSyntaxConfig,
) -> list[tuple[str, str]]:
    wrappers: list[tuple[str, str]] = []
    if has_shading:
        wrappers.append(("`", "`"))
    if is_superscript:
        wrappers.append(_extended_pair("superscript", syntax_config))
    if is_subscript:
        wrappers.append(_extended_pair("subscript", syntax_config))
    if is_strikethrough:
        wrappers.append(_extended_pair("strikethrough", syntax_config))
    if is_underline:
        wrappers.append(("<u>", "</u>"))
    if is_bold and is_italic and syntax_config.bold == syntax_config.italic:
        marker = "___" if syntax_config.bold == "underscore" else "***"
        wrappers.append((marker, marker))
    else:
        if is_italic:
            wrappers.append(_marker_pair("italic", syntax_config))
        if is_bold:
            wrappers.append(_marker_pair("bold", syntax_config))
    if has_highlight:
        wrappers.append(_extended_pair("highlight", syntax_config))
    # HTML containers enclose Markdown emphasis, so their angle brackets do
    # not invalidate emphasis delimiters next to ordinary prose.
    return [pair for pair in wrappers if not pair[0].startswith("<")] + [
        pair for pair in wrappers if pair[0].startswith("<")
    ]


def append_formatted_run_text(
    parts: list[str],
    raw_text: str,
    run: Any,
    *,
    syntax_config: DocxMarkdownSyntaxConfig,
    style_detector_config: StyleDetectorConfig | None = None,
    run_style_type: str | None = None,
    parent: Any = None,
) -> None:
    """Append one OOXML run's text using an explicit Markdown syntax policy.

    Formatting resolves character styles and direct ``w:rPr`` properties
    relative to the paragraph's presentation baseline. Adjacent runs with
    identical wrappers are coalesced so callers do not emit constructs such as
    ``**Hello ****World**``.  ``syntax_config`` is deliberately required: a
    request-scoped caller must not fall back to mutable process-wide policy.

    Args:
        parts: Output fragments accumulated by the paragraph renderer.
        raw_text: Plain text extracted from the run.
        run: The OOXML ``w:r`` element containing optional run properties.
        syntax_config: Markdown markers selected for the current request.
    """
    formatting = resolve_run_formatting(run, parent, structural_character_style=run_style_type in {"code", "quote"})
    effective = style_detector_config or StyleDetectorConfig()
    has_shading = (
        effective.wps_shading_enabled
        and formatting.shading_value not in {"nil", "none"}
        and formatting.shading_fill in _WPS_RUN_SHADING_GRAY_COLORS
    ) or (
        effective.word_shading_enabled
        and formatting.shading_value.startswith("pct")
        and formatting.shading_fill in {"FFFFFF", "AUTO", ""}
    )

    # Quote character styles can promote a whole paragraph to a blockquote,
    # but Markdown has no inline quote marker.  Mapping them to shading would
    # corrupt the text by emitting inline-code ticks.
    has_shading = has_shading or run_style_type == "code"

    if has_shading:
        outer_wrappers = _format_wrappers(
            has_shading=False,
            has_highlight=formatting.highlight,
            is_superscript=formatting.superscript,
            is_subscript=formatting.subscript,
            is_strikethrough=formatting.strike,
            is_underline=formatting.underline,
            is_bold=formatting.bold,
            is_italic=formatting.italic,
            syntax_config=syntax_config,
        )
        _append_inline_code_wrapped(parts, raw_text, outer_wrappers)
        return

    wrappers = _format_wrappers(
        has_shading=False,
        has_highlight=formatting.highlight,
        is_superscript=formatting.superscript,
        is_subscript=formatting.subscript,
        is_strikethrough=formatting.strike,
        is_underline=formatting.underline,
        is_bold=formatting.bold,
        is_italic=formatting.italic,
        syntax_config=syntax_config,
    )
    _append_wrapped(parts, raw_text, wrappers)


def markdown_link_destination(url: str) -> str:
    # OOXML targets are literal strings, not Markdown source escape pairs
    # or entities. Preserve each backslash and entity-shaped URI character.
    literal_target = (
        url.replace("&", "&amp;")
        .replace("\\", "%5C")
        .replace("<", "%3C")
        .replace(">", "%3E")
        .replace("\r", "%0D")
        .replace("\n", "%0A")
        .replace("\t", "%09")
    )
    return f"<{literal_target}>" if any(char.isspace() or char in "()<>\\" for char in url) else literal_target


def resolve_hyperlink_target(
    para: Any,
    hyperlink_element: Any,
    *,
    hyperlink_targets: dict[str, str] | None = None,
    navigation: HeadingNavigationIndex | None = None,
) -> str | None:
    """Resolve the real URL from a ``<w:hyperlink>`` element.

    Uses ``para.part.rels[rel_id].target_ref`` for ``r:id`` links. Without
    a relationship, a separate conservative reader may project an ordinary
    heading fragment after checking the untrusted hint and physical target.

    Args:
        para: A python-docx Paragraph object.
        hyperlink_element: The ``<w:hyperlink>`` lxml element.
        hyperlink_targets: External targets belonging to a raw paragraph's own part.

    Returns:
        The resolved URL string, or None if resolution fails.
    """
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rel_id = hyperlink_element.get(f"{{{r_ns}}}id")
    if not rel_id:
        from docwen_plugin_document.shared.heading_navigation import resolve_ordinary_heading_target

        return resolve_ordinary_heading_target(para, hyperlink_element, navigation=navigation)

    if hyperlink_targets is not None:
        return hyperlink_targets.get(rel_id)
    try:
        part = para.part
        rel = part.rels[rel_id]
        return rel.target_ref
    except (AttributeError, KeyError):
        return None


def _is_transparent_proof_marker(element: Any) -> bool:
    q = f"{{{NS_W}}}"
    return (
        element.tag == q + "proofErr"
        and set(element.attrib) == {q + "type"}
        and element.get(q + "type") in {"spellStart", "spellEnd", "gramStart", "gramEnd"}
        and not len(element)
        and element.text is None
        and element.tail is None
    )


def _complex_note_reference(children: list[Any], start: int, resolver: Any, parent: Any) -> tuple[str, int] | None:
    """Read Word's split-run NOTEREF form without swallowing unrelated content.

    Unsupported switches, nested fields, mixed boundary runs and malformed
    fields retain their ordinary visible cached projection.
    """
    q = f"{{{NS_W}}}"
    if _run_is_hidden(children[start], parent) or not run_metadata_is_valid(children[start]):
        return None
    first = [node for node in children[start] if node.tag != q + "rPr"]
    if len(first) != 1 or first[0].tag != q + "fldChar" or first[0].get(q + "fldCharType") != "begin":
        return None
    instruction: list[str] = []
    separated = False
    for index in range(start + 1, len(children)):
        run = children[index]
        # Word's proofing ranges can cross field boundaries. These empty
        # markers contribute no visible content or field instruction.
        if _is_transparent_proof_marker(run):
            continue
        if run.tag != q + "r" or _run_is_hidden(run, parent) or not run_metadata_is_valid(run):
            return None
        payload = [node for node in run if node.tag != q + "rPr"]
        if len(payload) == 1 and payload[0].tag == q + "fldChar":
            marker = payload[0].get(q + "fldCharType")
            if marker == "separate" and not separated:
                separated = True
            elif marker == "end" and separated:
                text = resolver("".join(instruction))
                return (text, index) if text is not None else None
            else:
                return None
        elif not separated and all(node.tag == q + "instrText" for node in payload):
            instruction.extend(node.text or "" for node in payload)
        elif separated and all(node.tag == q + "t" for node in payload):
            continue
        else:
            return None
    return None


def _hyperlink_field_target(instruction: str) -> str | None:
    """Read one static HYPERLINK destination without interpreting other fields."""
    tokens: list[str] = []
    quoted_tokens: list[bool] = []
    cursor = 0
    for match in re.finditer(r'"((?:[^"\\\r\n]|\\["\\])*)"|([^\s"]+)', instruction):
        if instruction[cursor : match.start()].strip(" \t") or (tokens and cursor == match.start()):
            return None
        quoted, unquoted = match.groups()
        tokens.append(re.sub(r'\\(["\\])', r"\1", quoted) if quoted is not None else unquoted)
        quoted_tokens.append(quoted is not None)
        cursor = match.end()
    if instruction[cursor:].strip(" \t") or len(tokens) < 2 or quoted_tokens[0] or tokens[0].upper() != "HYPERLINK":
        return None
    target = tokens[1]
    if not target or (target.startswith("\\") and not quoted_tokens[1]) or any(ord(char) < 32 for char in target):
        return None
    seen: set[str] = set()
    cursor = 2
    while cursor < len(tokens):
        switch = tokens[cursor].lower()
        if switch in seen or quoted_tokens[cursor]:
            return None
        seen.add(switch)
        cursor += 1
        if switch in {r"\h", r"\n"}:
            continue
        if switch not in {r"\l", r"\o", r"\t", r"\*"} or cursor == len(tokens):
            return None
        value = tokens[cursor]
        if value.startswith("\\") and not quoted_tokens[cursor]:
            return None
        cursor += 1
        if switch == r"\*" and value.upper() not in {"MERGEFORMAT", "CHARFORMAT"}:
            return None
        if switch == r"\l":
            if not value or "#" in target or any(ord(char) < 32 for char in value):
                return None
            target += "#" + value
    return target


def _complex_hyperlink(
    children: list[Any], start: int, parent: Any, covered_nodes: set[Any]
) -> tuple[str, list[Any], int] | None:
    """Recognize one complete split-run field, preserving its result runs."""
    q = f"{{{NS_W}}}"
    instruction: list[str] = []
    results: list[Any] = []
    separated = False
    for index in range(start, len(children)):
        run = children[index]
        if _is_transparent_proof_marker(run):
            continue
        if (
            run.tag != q + "r"
            or _run_is_hidden(run, parent)
            or not run_metadata_is_valid(run)
            or any(node in covered_nodes for node in run.iter())
        ):
            return None
        payload = [node for node in run if node.tag != q + "rPr"]
        if not payload:
            return None
        if len(payload) == 1 and payload[0].tag == q + "fldChar":
            if len(payload[0]) or payload[0].text is not None:
                return None
            kind = payload[0].get(q + "fldCharType")
            if kind == "begin" and index == start:
                continue
            if kind == "separate" and not separated and instruction:
                separated = True
                continue
            if kind == "end" and separated and results:
                target = _hyperlink_field_target("".join(instruction))
                return (target, results, index) if target is not None else None
            return None
        if index == start:
            return None
        if not separated and all(node.tag == q + "instrText" and not len(node) for node in payload):
            instruction.extend(node.text or "" for node in payload)
        elif separated and all(node.tag in {q + "t", q + "tab", q + "br", q + "cr"} for node in payload):
            results.append(run)
        else:
            return None
    return None


def _reference_covered_nodes(element: Any, spans: dict[Any, tuple[Any, str]]) -> set[Any]:
    """Map proven inclusive XML ranges without widening them to whole runs.

    A range can own a complete SDT or begin/end inside different runs. Only
    wholly contained subtrees are skipped; a boundary run still renders its
    text and breaks outside the field. Build one paragraph inventory for all
    spans, independent of the number of reference occurrences.
    """
    if not spans:
        return set()
    nodes = list(element.iter())
    positions = {node: index for index, node in enumerate(nodes)}
    ends: dict[Any, int] = {}
    for node in reversed(nodes):
        ends[node] = max((ends[child] for child in node), default=positions[node])
    intervals: list[tuple[int, int]] = []
    for first, (last, _token) in spans.items():
        start, end = positions.get(first), ends.get(last)
        if start is None or end is None or end < start:
            raise ValueError("authenticated reference range is outside its original paragraph")
        intervals.append((start, end))
    intervals.sort()
    if any(right[0] <= left[1] for left, right in pairwise(intervals)):
        raise ValueError("authenticated reference XML ranges overlap")
    covered: set[Any] = set()
    interval_index = 0
    for index, node in enumerate(nodes):
        while interval_index < len(intervals) and intervals[interval_index][1] < index:
            interval_index += 1
        if interval_index == len(intervals):
            break
        start, end = intervals[interval_index]
        if start <= index and ends[node] <= end:
            covered.add(node)
    return covered


def _render_paragraph_run_segments(
    para: Any,
    note_extractor: Any = None,
    preserve_formatting: bool = True,
    *,
    syntax_config: DocxMarkdownSyntaxConfig,
    style_detector_config: StyleDetectorConfig | None = None,
    split_page_breaks: bool,
    math_renderer: Callable[[Any], str | None] | None = None,
    observe_inline: Callable[[str, Any, str], None] | None = None,
    image_renderer: Callable[[Any], str] | None = None,
    root_element: Any | None = None,
    line_break_text: str = "\n",
    reference_spans: dict[Any, tuple[Any, str]] | None = None,
    literal_text: bool = False,
    escape_literal_text: bool = True,
    text_transform: Callable[[str], str] | None = None,
    style_parent: Any = None,
    hyperlink_targets: dict[str, str] | None = None,
    navigation: HeadingNavigationIndex | None = None,
) -> list[str]:
    """Render paragraph XML children into page-aware Markdown segments."""
    segments: list[list[str]] = [[]]
    element = root_element if root_element is not None else getattr(para, "_p", para)
    formatting_parent = style_parent if style_parent is not None else para
    spans = (reference_spans or {}) if not literal_text else {}
    covered_nodes = _reference_covered_nodes(element, spans)

    def _parts() -> list[str]:
        return segments[-1]

    def _append(text: str) -> None:
        if text:
            _parts().append(text)

    def _append_math(text: str) -> None:
        formula = match_formula(text) if not literal_text else None
        if formula is None or formula["end"] != len(text):
            _append(text)
            return
        multiline = not formula["is_inline"] and "\n" in text
        _append(_RenderedMathPart(text, multiline_display=multiline))

    def _handle_break(child: Any) -> None:
        if text_transform is not None:
            text_transform("\n")  # advance source coordinates; native breaks remain structural
        if observe_inline:
            observe_inline("break", child, "")
        break_type = child.get(f"{{{NS_W}}}type")
        if split_page_breaks and break_type == "page":
            segments.append([])
        else:
            # Only an actual OOXML break receives this projection. Literal
            # w:t text and already-rendered code/formatting remain untouched.
            _parts().append(line_break_text)

    def _process_hyperlink(child: Any, *, field: tuple[str, list[Any]] | None = None) -> None:
        nonlocal segments
        url = (
            field[0]
            if field is not None
            else resolve_hyperlink_target(para, child, hyperlink_targets=hyperlink_targets, navigation=navigation) or ""
        )
        destination = markdown_link_destination(url)
        if observe_inline and url:
            observe_inline("link", child if child is not None else field[1][0] if field else element, url)
        outer_segments = segments
        segments = [[]]
        try:
            if field is None:
                _process_children(child, allow_field_links=False)
            else:
                for run in field[1]:
                    _handle_run(run)
            hyperlink_segments = segments
        finally:
            segments = outer_segments
        if observe_inline and url:
            observe_inline("end_link", child, url)
        for index, parts in enumerate(hyperlink_segments):
            label = []
            for part in parts:
                if isinstance(part, _ResourceLessImagePart):
                    _append(_ResourceLessImagePart(linked=True))
                else:
                    label.append(part)
            text = join_markdown_parts(label)
            if text:
                _append(f"[{text}]({destination})" if url and not literal_text else text)
            if index < len(hyperlink_segments) - 1:
                if split_page_breaks:
                    segments.append([])
                else:
                    _parts().append("\n")

    def _process_children(parent: Any, *, allow_field_links: bool = True) -> None:
        children = list(parent)
        consumed_through = -1
        field_depth = 0
        for index, child in enumerate(children):
            if index <= consumed_through:
                continue
            if child in covered_nodes:
                reference = spans.get(child)
                if reference is not None:
                    _append(reference[1])
                continue
            tag = child.tag.split("}")[-1] if child.tag and "}" in child.tag else (child.tag or "")

            if tag == "r":
                resolver = getattr(note_extractor, "get_noteref_text", None) if not literal_text else None
                resolved = (
                    _complex_note_reference(children, index, resolver, formatting_parent)
                    if resolver is not None
                    else None
                )
                if resolved is not None:
                    reference, consumed_through = resolved
                    _append(reference)
                    continue
                hyperlink = (
                    _complex_hyperlink(children, index, formatting_parent, covered_nodes)
                    if field_depth == 0 and allow_field_links and not literal_text
                    else None
                )
                if hyperlink is not None:
                    target, result_runs, consumed_through = hyperlink
                    _process_hyperlink(None, field=(target, result_runs))
                    continue
                _handle_run(child)
                for marker in child.findall(f"{{{NS_W}}}fldChar"):
                    kind = marker.get(f"{{{NS_W}}}fldCharType")
                    if kind == "begin":
                        field_depth += 1
                    elif kind == "end":
                        field_depth = max(0, field_depth - 1)
            elif tag == "hyperlink":
                _process_hyperlink(child)
            elif tag == "fldSimple":
                q = f"{{{NS_W}}}"
                instruction = child.get(q + "instr", "")
                target = (
                    _hyperlink_field_target(instruction)
                    if field_depth == 0 and allow_field_links and not literal_text
                    else None
                )
                # NOTEREF requires a plain cached result. A static hyperlink
                # can also render native tabs and breaks, like its complex form.
                result_tags = {q + "rPr", q + "t"}
                if target is not None:
                    result_tags.update((q + "tab", q + "br", q + "cr"))
                runs = [run for run in child if not _is_transparent_proof_marker(run)]
                visible_runs = bool(runs) and all(
                    run.tag == q + "r"
                    and not _run_is_hidden(run, formatting_parent)
                    and run_metadata_is_valid(run)
                    and all(node.tag in result_tags for node in run)
                    for run in runs
                )
                if target is not None and visible_runs and not any(node in covered_nodes for node in child.iter()):
                    _process_hyperlink(child, field=(target, runs))
                    continue
                resolver = getattr(note_extractor, "get_noteref_text", None) if not literal_text else None
                reference = resolver(instruction) if resolver is not None and visible_runs else None
                if reference is not None:
                    _append(reference)
                else:
                    _process_children(child, allow_field_links=False)
            elif (
                tag == "sdt"
                and image_renderer is not None
                and not literal_text
                and child is resource_less_image_marker(parent)
            ):
                _append(image_renderer(child))
            elif tag in ("ins", "moveTo", "smartTag", "sdt", "sdtContent", "customXml"):
                _process_children(child, allow_field_links=allow_field_links and field_depth == 0)
            elif tag in ("del", "moveFrom"):
                pass  # skip tracked deletions
            elif tag in ("bookmarkStart", "bookmarkEnd") and observe_inline:
                observe_inline(tag, child, "")
            elif tag in ("oMath", "oMathPara"):
                if observe_inline:
                    observe_inline("formula", child, "".join(child.itertext()))
                if math_renderer is not None:
                    _append_math(math_renderer(child) or "")
                else:
                    # Pass through raw text; formula rendering is external.
                    for text_element in child.iter(f"{{{NS_W}}}t"):
                        _append(text_element.text or "")
            elif tag == "AlternateContent":
                # A modern Choice and compatibility Fallback normally encode
                # the same visible content.  Select one effective branch so we
                # neither drop the wrapper nor duplicate its payload.  If a
                # Choice has no content understood by this renderer, try the
                # next Choice and finally Fallback.
                branches: dict[str, list[Any]] = {"Choice": [], "Fallback": []}
                for branch in child:
                    branch_tag = branch.tag.split("}")[-1] if branch.tag and "}" in branch.tag else (branch.tag or "")
                    if branch_tag in branches:
                        branches[branch_tag].append(branch)
                for branch_kind in ("Choice", "Fallback"):
                    branch_rendered = False
                    for branch in branches[branch_kind]:
                        before = [list(segment) for segment in segments]
                        _process_children(branch, allow_field_links=allow_field_links and field_depth == 0)
                        if segments != before:
                            branch_rendered = True
                            break
                    if branch_rendered:
                        break

    def _append_run_text(run: Any, text: str) -> None:
        if observe_inline:
            observe_inline("text", run, text)
        if text_transform is not None:
            text = text_transform(text)
        if not text:
            return
        w_ns = NS_W
        if literal_text:
            _append(text)
            return

        # ── M1: Task list checkbox detection ────────────────────────────
        # Unicode checkbox characters (detect before any formatting)
        checkbox_map_unicode = {
            "\u2610": "- [ ]",
            "\u2611": "- [x]",
            "\u2612": "- [~]",
        }
        if text in checkbox_map_unicode:
            _append(checkbox_map_unicode[text])
            return

        # Wingdings font checkbox characters
        run_properties = run.find(f"{{{w_ns}}}rPr")
        if run_properties is not None:
            run_fonts = run_properties.find(f"{{{w_ns}}}rFonts")
            if run_fonts is not None:
                font_name = (
                    run_fonts.get(f"{{{w_ns}}}ascii")
                    or run_fonts.get(f"{{{w_ns}}}hAnsi")
                    or run_fonts.get(f"{{{w_ns}}}cs")
                    or ""
                )
                if font_name and "wingdings" in font_name.lower():
                    wingdings_map = {
                        "\u00a8": "- [ ]",  # ¨ → unchecked
                        "\u00b0": "- [x]",  # ° → checked
                        "\u00d7": "- [~]",  # × → uncertain
                    }
                    if text in wingdings_map:
                        _append(wingdings_map[text])
                        return

        if not preserve_formatting:
            if not escape_literal_text:
                _append(text)
                return
            append_literal_run_text(_parts(), text)
            return

        append_formatted_run_text(
            _parts(),
            text,
            run,
            syntax_config=syntax_config,
            style_detector_config=style_detector_config,
            run_style_type=resolve_run_style_type(run, formatting_parent, style_detector_config),
            parent=formatting_parent,
        )

    def _handle_run(run: Any) -> None:
        w_ns = NS_W
        if _run_is_hidden(run, formatting_parent):
            return
        text_parts: list[str] = []

        def _flush_text() -> None:
            if text_parts:
                _append_run_text(run, "".join(text_parts))
                text_parts.clear()

        for child in run:
            if child in covered_nodes:
                _flush_text()
                reference = spans.get(child)
                if reference is not None:
                    _append(reference[1])
                continue
            tag = child.tag.split("}")[-1] if child.tag and "}" in child.tag else (child.tag or "")
            if tag == "t" and child.text is not None:
                text_parts.append(child.text)
            elif tag in ("drawing", "pict", "AlternateContent") and image_renderer is not None and not literal_text:
                _flush_text()
                image = image_renderer(child)
                if "\n" in image and _parts():
                    _append("\n\n")
                _append(_ResourceLessImagePart() if image == RESOURCELESS_IMAGE_CARRIER else image)
            elif tag == "tab":
                _flush_text()
                if observe_inline:
                    observe_inline("text", run, "\t")
                _parts().append(text_transform("\t") if text_transform is not None else "\t")
            elif tag == "noBreakHyphen":
                text_parts.append("\u2011")
            elif tag == "softHyphen":
                text_parts.append("\u00ad")
            elif tag in ("br", "cr"):
                _flush_text()
                _handle_break(child)
            elif tag == "footnoteReference" and note_extractor is not None and not literal_text:
                _flush_text()
                w_id = child.get(f"{{{w_ns}}}id")
                if w_id is not None:
                    _append(note_extractor.get_reference_text("footnote", int(w_id)))
            elif tag == "endnoteReference" and note_extractor is not None and not literal_text:
                _flush_text()
                w_id = child.get(f"{{{w_ns}}}id")
                if w_id is not None:
                    _append(note_extractor.get_reference_text("endnote", int(w_id)))

        _flush_text()

    _process_children(element)
    return [_join_paragraph_parts(parts) for parts in segments]


def render_paragraph_runs(
    para: Any,
    note_extractor: Any = None,
    preserve_formatting: bool = True,
    *,
    syntax_config: DocxMarkdownSyntaxConfig,
    style_detector_config: StyleDetectorConfig | None = None,
    math_renderer: Callable[[Any], str | None] | None = None,
    observe_inline: Callable[[str, Any, str], None] | None = None,
    image_renderer: Callable[[Any], str] | None = None,
    reference_spans: dict[Any, tuple[Any, str]] | None = None,
    literal_text: bool = False,
    escape_literal_text: bool = True,
    text_transform: Callable[[str], str] | None = None,
    style_parent: Any = None,
    hyperlink_targets: dict[str, str] | None = None,
    navigation: HeadingNavigationIndex | None = None,
) -> str:
    """Render paragraph XML children in order, producing Markdown text.

    Handles ``w:hyperlink`` (resolving ``r:id`` to target URL),
    ``w:r`` (with bold/italic/underline/strikethrough formatting),
    and delegating ``w:footnoteReference``/``w:endnoteReference`` to
    ``NoteExtractor.get_reference_text()``.

    Args:
        para: A python-docx Paragraph object.
        note_extractor: Optional NoteExtractor for inline note references.
        preserve_formatting: If True, emit ``**bold**`` etc.
        syntax_config: Inline Markdown syntax policy owned by this request.
        style_parent: Document-owning parent for raw XML from another part.
            It supplies styles only, never relationships for that other part.

    Returns:
        Markdown string for the paragraph content.
    """
    return _render_paragraph_run_segments(
        para,
        note_extractor=note_extractor,
        preserve_formatting=preserve_formatting,
        syntax_config=syntax_config,
        style_detector_config=style_detector_config,
        split_page_breaks=False,
        math_renderer=math_renderer,
        image_renderer=image_renderer,
        observe_inline=observe_inline,
        reference_spans=reference_spans,
        literal_text=literal_text,
        escape_literal_text=escape_literal_text,
        text_transform=text_transform,
        style_parent=style_parent,
        hyperlink_targets=hyperlink_targets,
        navigation=navigation,
    )[0]


def render_paragraph_runs_split_on_page_breaks(
    para: Any,
    note_extractor: Any = None,
    preserve_formatting: bool = True,
    *,
    syntax_config: DocxMarkdownSyntaxConfig,
    style_detector_config: StyleDetectorConfig | None = None,
    math_renderer: Callable[[Any], str | None] | None = None,
    image_renderer: Callable[[Any], str] | None = None,
    line_break_text: str = "\n",
    reference_spans: dict[Any, tuple[Any, str]] | None = None,
    literal_text: bool = False,
    escape_literal_text: bool = True,
    text_transform: Callable[[str], str] | None = None,
    navigation: HeadingNavigationIndex | None = None,
) -> list[str]:
    """Render rich Markdown segments separated at accepted page breaks.

    Unlike the legacy plain-text splitter, this walks the paragraph OOXML in
    document order and therefore retains formatting, hyperlinks, accepted
    revisions, note references, formulas supplied by ``math_renderer``, and
    text on either side of a page break inside the same run. Empty segments are
    retained so the caller can collapse adjacent separators deterministically.
    """
    return _render_paragraph_run_segments(
        para,
        note_extractor=note_extractor,
        preserve_formatting=preserve_formatting,
        syntax_config=syntax_config,
        style_detector_config=style_detector_config,
        split_page_breaks=True,
        math_renderer=math_renderer,
        image_renderer=image_renderer,
        line_break_text=line_break_text,
        reference_spans=reference_spans,
        literal_text=literal_text,
        escape_literal_text=escape_literal_text,
        text_transform=text_transform,
        navigation=navigation,
    )
