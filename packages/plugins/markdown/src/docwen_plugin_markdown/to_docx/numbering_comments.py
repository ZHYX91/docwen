"""Review comments anchored only to request-owned, newly inserted numbering."""

from __future__ import annotations

import re
import secrets
import unicodedata
from bisect import bisect_left, bisect_right
from copy import deepcopy
from dataclasses import dataclass
from typing import Any

from docx.oxml.ns import qn
from docx.text.run import Run

from docwen_core.docx_comments import append_docx_comment
from docwen_core.links import markdown_heading_ranges
from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.text.heading_numbering import marked_heading_prefix
from docwen_plugin_markdown.renderer_inlines import serialize_inlines_to_markdown

NUMBERING_REVIEW_TEXT = "此序号由软件自动添加，请核对标题级别及编号是否正确。"


@dataclass(frozen=True, slots=True)
class NumberingPrefix:
    """Generated number for review and proven prefix changes for navigation."""

    original: str
    projected: str
    removed: str = ""


class NumberingProvenance:
    """Carry number changes through links and embeds, before the final parse.

    Markers are removed before the final Markdown parse, preserving custom
    prefix formatting and source/carrier identity. Final source offsets identify
    the original numbered headings even when embeds add identical headings.
    """

    def __init__(self, source: str) -> None:
        self._scope = f"DWNUM{secrets.token_hex(24)}X"
        while self._scope in source:
            self._scope = f"DWNUM{secrets.token_hex(24)}X"
        self._prefixes: dict[str, tuple[str, str]] = {}
        self._removed_prefixes: dict[str, str] = {}
        self._pattern = re.compile(re.escape(self._scope) + r"[0-9]+[CZ] ")

    def mark(self, prefix: str, authored_title: str) -> str:
        if not prefix.rstrip():
            return ""
        # Keep the original whitespace boundary before the scheme prefix so
        # link processing sees the same bare-URL and inline-delimiter context.
        marker = f"{self._scope}{len(self._prefixes)}Z "
        self._prefixes[marker] = (prefix, self.strip_markers(authored_title))
        return marker

    def mark_removed(self, prefix: str) -> str:
        marker = f"{self._scope}{len(self._removed_prefixes)}C "
        self._removed_prefixes[marker] = prefix
        return marker

    def strip_markers(self, text: str) -> str:
        def strip(match: re.Match[str]) -> str:
            marker = match.group()
            return "" if marker in self._prefixes or marker in self._removed_prefixes else marker

        return self._pattern.sub(strip, text)

    def prepare_source(
        self,
        source: str,
        *,
        projection: MarkdownProjection | None = None,
        extended_headings: bool = False,
        structural_tables: bool = False,
    ) -> tuple[str, list[NumberingPrefix], int]:
        if not self._prefixes and not self._removed_prefixes:
            return source, [], 0
        output: list[str] = []
        positions: dict[int, tuple[str, str]] = {}
        removed_positions: dict[int, str] = {}
        cursor = 0
        removed = 0
        for match in self._pattern.finditer(source):
            marker = match.group()
            label = self._prefixes.get(marker)
            removed_prefix = self._removed_prefixes.get(marker)
            if label is None and removed_prefix is None:
                continue
            output.append(source[cursor : match.start()])
            position = match.start() - removed
            if label is not None:
                prefix, title = label
                leading = len(prefix) - len(prefix.lstrip(" \t"))
                # ATX/Setext heading parsing consumes prefix-leading ASCII space
                # and tab characters. Move only across those exact owned bytes.
                if source[match.end() : match.end() + leading] != prefix[:leading]:
                    leading = 0
                positions[position + leading] = (prefix[leading:], title)
            if removed_prefix is not None:
                removed_positions[position] = removed_prefix
            if projection:
                projection.edit(match.start(), match.end(), "")
            removed += match.end() - match.start()
            cursor = match.end()
        output.append(source[cursor:])
        clean = "".join(output)
        if projection:
            projection.finish(clean)
        prefixes = []
        removed_starts = sorted(removed_positions)
        for heading in markdown_heading_ranges(
            clean, extended_headings=extended_headings, structural_tables=structural_tables
        ):
            original, authored = positions.pop(heading.text_start, ("", ""))
            heading_source = clean[heading.text_start : heading.text_end]
            # Links may rewrite the prefix. The intact authored suffix proves where it ends.
            if authored and heading_source.endswith(authored):
                projected = heading_source[: -len(authored)]
            elif heading_source.startswith(original):
                projected = original
            elif heading_source == original.rstrip(" \t"):
                projected = heading_source
            else:
                projected = ""
            first = bisect_left(removed_starts, heading.text_start)
            last = bisect_right(removed_starts, heading.text_end)
            removed_prefix = removed_positions[removed_starts[first]] if last - first == 1 else ""
            prefixes.append(NumberingPrefix(original, projected, removed_prefix))
        return clean, prefixes, len(positions)


def add_numbering_review(document: Any, run: Any) -> None:
    """Attach the numbering review using the shared template-safe writer."""
    append_docx_comment(document, [run], text=NUMBERING_REVIEW_TEXT)


def annotate_numbering_prefixes(
    nodes: list[dict[str, Any]], prefixes: list[NumberingPrefix], *, comments: bool = True, text_numbering: bool = False
) -> int:
    """Bind the numbering transform's exact inventory to parsed headings.

    Do not infer ownership from visible numbers: authored handwritten numbers
    remain part of the title. Blank scheme levels still consume inventory slots.
    """
    headings: list[dict[str, Any]] = []

    def visit(items: list[dict[str, Any]]) -> None:
        for item in items:
            if item.get("type") == "footnotes":
                # Notes are rendered separately and their headings never
                # received incoming-text numbering in the source transform.
                continue
            if item.get("type") == "heading":
                headings.append(item)
                # A preserved provenance label is literal numbering too, but
                # it is not newly inserted and must not receive a review.
                if (
                    text_numbering
                    and marked_heading_prefix(serialize_inlines_to_markdown(item.get("children", []))) is not None
                ):
                    item["_docwen_text_numbering"] = True
            else:
                visit(item.get("children", []))

    visit(nodes)
    if len(headings) != len(prefixes):
        return sum(bool(prefix.original.rstrip()) for prefix in prefixes) if comments else 0
    skipped = 0
    for node, prefix in zip(headings, prefixes, strict=True):
        if prefix.removed:
            node["_docwen_removed_numbering_prefix"] = prefix.removed
        # Whitespace separating a number from its title is not the number.
        number = prefix.original.rstrip()
        if not number:
            continue
        if text_numbering:
            node["_docwen_text_numbering"] = True
            node["_docwen_inserted_numbering_prefix"] = prefix.projected
        if not comments:
            continue
        children = node.get("children", [])
        if not children or children[0].get("type") != "text" or not children[0].get("raw", "").startswith(number):
            skipped += 1
            continue
        node["_docwen_added_number"] = number
    return skipped


def annotate_native_numbering(nodes: list[dict[str, Any]], supported_levels: set[int]) -> None:
    """Mark rendered headings receiving this request's native numbering."""
    for node in nodes:
        if node.get("type") == "footnotes":
            continue
        if node.get("type") == "heading":
            if node.get("attrs", {}).get("level", 1) in supported_levels:
                node["_docwen_native_number_review"] = True
        else:
            annotate_native_numbering(node.get("children", []), supported_levels)


def add_native_numbering_review(document: Any, paragraph: Any) -> tuple[Run, Run] | None:
    """Anchor native-number reviews to the first visible title character.

    Word-generated labels are not runs. Split only the selected text node,
    retaining hyperlinks, run formatting and other run children unchanged.
    Call before merging body text so an empty heading cannot borrow its anchor.
    Return the bounds of the split run so other annotations can retain its span.
    """
    for text in paragraph._p.iter(qn("w:t")):
        value = text.text or ""
        index = next(
            (i for i, char in enumerate(value) if not char.isspace() and unicodedata.category(char) != "Cf"), None
        )
        if index is None:
            continue
        run = text.getparent()
        if run is None or run.tag != qn("w:r"):
            continue
        if _run_is_hidden(Run(run, paragraph), paragraph):
            continue
        suffix = deepcopy(run)
        anchor = deepcopy(run)
        position = list(run).index(text)
        for child in list(anchor):
            if child.tag != qn("w:rPr"):
                anchor.remove(child)
        anchor_text = deepcopy(text)
        anchor_text.text = value[index]
        anchor.append(anchor_text)
        for child in list(suffix)[:position]:
            if child.tag != qn("w:rPr"):
                suffix.remove(child)
        suffix_text = suffix.find(qn("w:t"))
        assert suffix_text is not None
        suffix_text.text = value[index + 1 :]
        suffix_text.set(qn("xml:space"), "preserve")
        for child in list(run)[position + 1 :]:
            run.remove(child)
        text.text = value[:index]
        text.set(qn("xml:space"), "preserve")
        run.addnext(anchor)
        anchor.addnext(suffix)
        add_numbering_review(document, Run(anchor, paragraph))
        return Run(run, paragraph), Run(suffix, paragraph)
    return None


def _run_is_hidden(run: Any, paragraph: Any) -> bool:
    """Honor explicit visibility and inherited character/paragraph formatting."""
    if run.font.hidden is not None:
        return bool(run.font.hidden)
    for style in (run.style, paragraph.style):
        seen: set[str] = set()
        while style is not None and style.style_id not in seen:
            seen.add(style.style_id)
            if style.font.hidden is not None:
                return bool(style.font.hidden)
            style = style.base_style
    return False
