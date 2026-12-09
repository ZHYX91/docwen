"""Ordinary heading navigation, isolated from frozen semantic block anchors."""

from __future__ import annotations

import re
import secrets
from bisect import bisect_right
from collections import Counter, defaultdict
from dataclasses import dataclass
from typing import Any
from urllib.parse import unquote

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links import encode_markdown_angle_destination, markdown_heading_ranges, markdown_source_owners
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_plugin_markdown.renderer_inlines import extract_text_content, plain_link_label

_HEADING_ID = re.compile(r"[ \t]+\{#([A-Za-z0-9-]{1,128})\}\Z")


@dataclass(frozen=True, slots=True)
class NavigationResolution:
    anchor: str | None
    fallback_mode: str
    fallback_text: str


class DocxNavigationLinks:
    """Resolve only unique rendered heading nodes, never ordinary ^block IDs."""

    def __init__(self, config: LinkRuntimeConfig, *, allow_implicit: bool) -> None:
        self.allow_implicit = allow_implicit
        self.config = config
        self.prefix = "docwen-navigation:" + secrets.token_hex(20)
        self.links: dict[str, tuple[str, str, str]] = {}
        self.hints: dict[str, str] = {}
        self.targets: dict[str, str] = {}
        self.nodes: dict[int, tuple[str, str]] = {}
        self._heading_marker_prefix = ""
        self._heading_markers: dict[str, tuple[str, str]] = {}

    def mark_heading_ids(self, source: str, extensions: MarkdownExtensions) -> str:
        """Mint private tokens from authored ATX headings before link processing."""
        if "{#" not in source:
            return source
        owners = markdown_source_owners(
            source,
            full_document=True,
            extended_headings=extensions.extended_headings,
            structural_tables=extensions.structural_tables,
        )
        starts = [owner.start for owner in owners]
        marker_prefix = "DOCWENHEADING" + secrets.token_hex(20) + "X"
        while marker_prefix in source:
            marker_prefix += "X"
        self._heading_marker_prefix = marker_prefix
        cursor = 0
        chunks: list[str] = []
        for heading in markdown_heading_ranges(
            source, extended_headings=extensions.extended_headings, structural_tables=extensions.structural_tables
        ):
            if heading.style != "atx":
                continue
            title = source[heading.text_start : heading.text_end]
            match = _HEADING_ID.search(title)
            if match is None or not title[: match.start()].strip():
                continue
            start = heading.text_start + match.start()
            preceding = bisect_right(starts, start) - 1
            if preceding >= 0 and owners[preceding].end > start:
                continue

            marker = marker_prefix + str(len(self._heading_markers)) + "X"
            self._heading_markers[marker] = (match.group(1), match.group())
            chunks.extend((source[cursor:start], " ", marker))
            cursor = heading.text_end
        chunks.append(source[cursor:])
        return "".join(chunks)

    def attach_heading_ids(self, nodes: list[dict[str, Any]]) -> None:
        """Consume declarations on ATX nodes and recover literal text elsewhere."""
        if not self._heading_markers:
            return
        pattern = re.compile(r" ?(" + re.escape(self._heading_marker_prefix) + r"[0-9]+X)")

        def restore(match: re.Match[str]) -> str:
            declaration = self._heading_markers.get(match.group(1))
            if declaration is None:
                return match.group()
            original = declaration[1]
            return original if match.group().startswith(" ") else original.lstrip(" \t")

        def visit(items: list[dict[str, Any]]) -> None:
            for node in items:
                children = node.get("children", [])
                if node.get("type") == "heading" and node.get("style") == "atx" and children:
                    final = children[-1]
                    if final.get("type") == "text":
                        title, _, marker = final.get("raw", "").rpartition(" ")
                        if marker in self._heading_markers:
                            if title:
                                final["raw"] = title
                            else:
                                children.pop()
                            if children:
                                node["_docwen_heading_id"] = self._heading_markers[marker][0]
                raw = node.get("raw")
                if isinstance(raw, str):
                    node["raw"] = pattern.sub(restore, raw)
                visit(children)

        visit(nodes)

    def issue(self, label: str, target: str, original: str, syntax: str) -> str:
        if not target.startswith("#"):
            return f"[{label}](<{encode_markdown_angle_destination(target)}>)"
        mode = self.config.wiki_hyperlink_fallback if syntax == "wiki" else self.config.markdown_hyperlink_fallback
        visible = plain_link_label(label)
        fallback = target if mode == "extract_address" else visible if mode == "extract_text" else original
        token = self.prefix + str(len(self.links))
        self.links[token] = (unquote(target[1:]), mode, fallback)
        self.hints[token] = target
        return f"[{label}](<{token}>)"

    def prepare(self, nodes: list[dict[str, Any]], allocator: Any) -> None:
        candidates: dict[str, list[dict[str, Any]]] = defaultdict(list)
        explicit_counts = Counter(identifier for identifier, _ in self._heading_markers.values())
        explicit: dict[str, list[dict[str, Any]]] = defaultdict(list)

        def visit(items: list[dict[str, Any]]) -> None:
            for node in items:
                if node.get("type") == "heading":
                    identifier = node.get("_docwen_heading_id")
                    if identifier is not None:
                        explicit[identifier].append(node)
                    if self.allow_implicit:
                        title = extract_text_content(node.get("children", [])).strip()
                        keys = {title, re.sub(r"[^\w\- ]", "", title.lower()).replace(" ", "-")}
                        for key in keys:
                            if key and not key.startswith("^"):
                                candidates[key].append(node)
                visit(node.get("children", []))

        visit(nodes)
        for fragment, _mode, _fallback in self.links.values():
            if fragment in explicit_counts:
                if explicit_counts[fragment] != 1:
                    continue
                matching = explicit.get(fragment, [])
            else:
                matching = candidates.get(fragment, [])
            if len(matching) != 1:
                continue
            node = matching[0]
            if id(node) not in self.nodes:
                name = "DWNav_" + secrets.token_hex(16)
                self.nodes[id(node)] = (name, allocator.reserve(name))
            self.targets[fragment] = self.nodes[id(node)][0]

    def bind(self, node: dict[str, Any], paragraph: Any) -> None:
        binding = self.nodes.get(id(node))
        if binding is None:
            return
        name, bookmark_id = binding
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), bookmark_id)
        start.set(qn("w:name"), name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), bookmark_id)
        paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, start)
        paragraph._p.append(end)

    def resolve(self, target: str) -> NavigationResolution | None:
        entry = self.links.get(target)
        if entry is None:
            return None
        fragment, mode, fallback = entry
        return NavigationResolution(self.targets.get(fragment), mode, fallback)
