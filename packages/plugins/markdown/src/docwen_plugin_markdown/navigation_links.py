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
from docwen_core.links.resource_occurrences import wiki_embed_uses_authored_heading
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.models.semantic_document import SemanticGeneratedSource, SemanticMarkdownSource
from docwen_core.text.heading_numbering import WORD_JOINER
from docwen_plugin_markdown.mistune_extensions import create_extended_markdown
from docwen_plugin_markdown.renderer_inlines import extract_text_content, plain_link_label

_HEADING_ID = re.compile(r"[ \t]+\{#([A-Za-z0-9-]{1,128})\}\Z")


@dataclass(frozen=True, slots=True)
class NavigationResolution:
    anchor: str | None
    fallback_mode: str
    fallback_text: str


@dataclass(frozen=True, slots=True)
class _NavigationLink:
    segment: str
    fragment: str
    fallback_mode: str
    fallback_text: str
    authored: str


def _heading_labels(children: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Keep label selection independent of host resolution, without changing Word alt text."""
    projected = []
    for child in children:
        if child.get("type") == "image" and wiki_embed_uses_authored_heading(child.get("_docwen_authored_inline", "")):
            child = {"type": "text", "raw": child["_docwen_authored_inline"]}
        elif child.get("children"):
            child = {**child, "children": _heading_labels(child["children"])}
        projected.append(child)
    return projected


class DocxNavigationLinks:
    """Resolve only unique rendered heading nodes, never ordinary ^block IDs."""

    def __init__(self, config: LinkRuntimeConfig, *, allow_implicit: bool) -> None:
        self.allow_implicit = allow_implicit
        self.config = config
        self.prefix = "docwen-navigation:" + secrets.token_hex(20)
        self.links: dict[str, _NavigationLink] = {}
        self._external_source: dict[str, str] = {}
        self._wiki_tokens: set[str] = set()
        self.hints: dict[str, str] = {}
        self.targets: dict[tuple[str, str], str] = {}
        self.projection: MarkdownProjection | None = None
        self.origins: dict[str, SemanticMarkdownSource | SemanticGeneratedSource] = {}
        self.unresolved: dict[str, SemanticMarkdownSource | None] = {}
        self._segment = ""
        self._explicit_counts: Counter[tuple[str, str]] = Counter()
        self.nodes: dict[int, tuple[str, str]] = {}
        self._heading_marker_prefix = ""
        self._heading_markers: dict[str, tuple[str, str]] = {}

    def begin_segment(self, segment_id: str) -> None:
        self._segment = segment_id
        self._heading_markers.clear()

    def end_segment(self, nodes: list[dict[str, Any]]) -> None:
        """Keep heading ownership through heading merges and list reconstruction."""
        for node in nodes:
            if node.get("type") == "heading":
                node["_docwen_navigation_segment"] = self._segment
            self.end_segment(node.get("children", []))

    def mark_heading_ids(
        self, source: str, extensions: MarkdownExtensions, *, projection: MarkdownProjection | None = None
    ) -> str:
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
            self._explicit_counts[self._segment, match.group(1)] += 1
            chunks.extend((source[cursor:start], " ", marker))
            if projection:
                projection.edit(start, heading.text_end, " " + marker)
            cursor = heading.text_end
        chunks.append(source[cursor:])
        result = "".join(chunks)
        return projection.finish(result) if projection else result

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
                                from docwen_plugin_markdown.parsed_sources import sliced_text

                                children[-1] = sliced_text(final, 0, len(title))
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
        origin = self.projection.current_link if self.projection else None
        if not target.startswith("#"):
            destination = encode_markdown_angle_destination(target)
            if syntax != "wiki" and "![" not in original:
                return f"[{label}](<{destination}>)"
            # Carry the wrapper through image materialization without modifying its URL.
            token = f"{self.prefix}source{len(self._external_source)}"
            if origin:
                self.origins[token] = origin
            self._external_source[token] = original
            if syntax == "wiki":
                self._wiki_tokens.add(token)
            return f'[{label}](<{destination}> "{token}")'
        mode = self.config.wiki_hyperlink_fallback if syntax == "wiki" else self.config.markdown_hyperlink_fallback
        visible = plain_link_label(label)
        fallback = target if mode == "extract_address" else visible if mode == "extract_text" else original
        token = self._anchor(target, mode, fallback, original, origin)
        if syntax == "wiki":
            self._wiki_tokens.add(token)
        return f"[{label}](<{token}>)"

    def _anchor(
        self,
        target: str,
        mode: str,
        fallback: str,
        original: str,
        origin: SemanticMarkdownSource | SemanticGeneratedSource | None,
    ) -> str:
        token = self.prefix + str(len(self.links))
        if origin:
            self.origins[token] = origin
        self.links[token] = _NavigationLink(self._segment, unquote(target[1:]), mode, fallback, original)
        self.hints[token] = target
        return token

    def attach_sources(self, nodes: list[dict[str, Any]], authored: str) -> None:
        """Recover occurrence identity before freezing, including links inside notes."""
        for node in nodes:
            if node.get("type") == "link":
                attrs = node.get("attrs", {})
                source = self.origins.get(attrs.get("url")) or self.origins.get(attrs.get("title"))
                if attrs.get("url") in self._wiki_tokens or attrs.get("title") in self._wiki_tokens:
                    node["_docwen_wiki_link"] = True
                    if attrs.get("title") in self._wiki_tokens:
                        attrs.pop("title")
                if source:
                    node["_markdown_source"] = source
                elif node.get("ref") and self.config.non_embed_markdown_mode == "hyperlink":
                    # Plain, collapsed and shortcut references are owned by Mistune.
                    # Bind their actual occurrence after it has selected a definition.
                    target = attrs.get("url", "")
                    origin = node.get("_markdown_source")
                    if target.startswith("#") and isinstance(origin, SemanticMarkdownSource):
                        original = authored[origin.start : origin.end]
                        mode = self.config.markdown_hyperlink_fallback
                        fallback = target if mode == "extract_address" else original
                        attrs["url"] = self._anchor(target, mode, fallback, original, origin)
            self.attach_sources(node.get("children", []), authored)

    @property
    def unresolved_count(self) -> int:
        return len(self.unresolved)

    def unique_headings(self, nodes: list[dict[str, Any]]) -> dict[tuple[str, str], dict[str, Any]]:
        """Use the same ambiguity and explicit-ID rules during planning and binding."""
        candidates: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
        explicit: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
        parse_inline = create_extended_markdown().inline

        def visit(items: list[dict[str, Any]]) -> bool:
            contains_authored_image = False
            for node in items:
                if "_document_semantics_table" in node:
                    children_contain_image = visit(node["_document_semantics_table"]["anchors"])
                else:
                    children_contain_image = visit(node.get("children", []))
                contains_authored_image |= children_contain_image
                if node.get("type") == "heading":
                    segment = node.get("_docwen_navigation_segment", "")
                    identifier = node.get("_docwen_heading_id")
                    if identifier is not None:
                        explicit[segment, identifier].append(node)
                    if self.allow_implicit:
                        title = extract_text_content(_heading_labels(node.get("children", [])), include_math=True)
                        if prefix := node.get("_docwen_inserted_numbering_prefix"):
                            # Match the request-owned decoration without treating handwritten numbers as decoration.
                            visible_prefix = extract_text_content(parse_inline(prefix, {}), include_math=True)
                            title = (
                                "" if title.rstrip() == visible_prefix.rstrip() else title.removeprefix(visible_prefix)
                            )
                        title = title.strip()
                        titles = {title}
                        if title and (removed_prefix := node.get("_docwen_removed_numbering_prefix")):
                            visible_number = extract_text_content(
                                parse_inline(removed_prefix.replace(WORD_JOINER, ""), {}), include_math=True
                            )
                            titles.add((visible_number + title).strip())
                        keys = titles | {re.sub(r"[^\w\- ]", "", title.lower()).replace(" ", "-") for title in titles}
                        for key in keys:
                            if key and not key.startswith("^"):
                                candidates[segment, key].append(node)
                elif node.get("type") == "link":
                    attrs = node.get("attrs", {})
                    link = self.links.get(attrs.get("url", ""))
                    if link is not None:
                        node["_docwen_authored_inline"] = link.authored
                    title = attrs.get("title", "")
                    if title in self._external_source:
                        attrs.pop("title")
                        if children_contain_image:
                            node["_docwen_authored_inline"] = self._external_source[title]
                elif node.get("type") == "image" and "_docwen_authored_inline" in node:
                    contains_authored_image = True
            return contains_authored_image

        visit(nodes)
        for fragment, count in self._explicit_counts.items():
            candidates[fragment] = explicit.get(fragment, []) if count == 1 else []
        return {key: matches[0] for key, matches in candidates.items() if len(matches) == 1}

    def prepare(self, nodes: list[dict[str, Any]], allocator: Any) -> None:
        unique = self.unique_headings(nodes)
        for link in self.links.values():
            fragment = (link.segment, link.fragment)
            node = unique.get(fragment)
            if node is None:
                continue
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
        anchor = self.targets.get((entry.segment, entry.fragment))
        if anchor is None:
            origin = self.origins.get(target)
            self.unresolved[target] = origin if isinstance(origin, SemanticMarkdownSource) else None
        return NavigationResolution(anchor, entry.fallback_mode, entry.fallback_text)
