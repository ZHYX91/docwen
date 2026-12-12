"""Freeze Markdown content once and project Word formatting from its ordered owners.

Only format-specific attributes live beside the neutral tree. Neither the parser's
child lists nor the table's physical coverage grid survive this boundary.
"""

from __future__ import annotations

from collections import deque
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from types import MappingProxyType
from typing import Any

from docwen_core.models.semantic_document import (
    SemanticBlock,
    SemanticBreak,
    SemanticDocument,
    SemanticFormula,
    SemanticImage,
    SemanticIndex,
    SemanticInline,
    SemanticLink,
    SemanticList,
    SemanticListItem,
    SemanticMarkdownSource,
    SemanticNode,
    SemanticParagraph,
    SemanticQuote,
    SemanticRaw,
    SemanticRawInline,
    SemanticSpan,
    SemanticTable,
    SemanticTableCell,
    SemanticText,
    derive_table_header_shape,
    index_semantic_document,
)
from docwen_plugin_markdown.renderer_inlines import _parse_docwen_image_size, extract_text_content
from docwen_plugin_markdown.text_tokens import literal_text, visible_text

type Token = dict[str, Any]


class _Sequence(tuple):
    """Preserve the distinction between mutable Word properties and immutable tuples."""


def _freeze(value: Any) -> Any:
    if isinstance(value, dict):
        return MappingProxyType({k: _freeze(v) for k, v in value.items()})
    if isinstance(value, list):
        return _Sequence(_freeze(v) for v in value)
    return value


def _properties(value: Any) -> Any:
    if isinstance(value, Mapping):
        return {k: _properties(v) for k, v in value.items()}
    if isinstance(value, _Sequence):
        return [_properties(v) for v in value]
    return value


@dataclass(frozen=True, slots=True)
class MarkdownContent:
    document: SemanticDocument
    index: SemanticIndex
    properties: Mapping[int, Mapping[str, Any]]
    resources: Mapping[str, str]

    def word_blocks(self) -> list[Token]:
        """Build the renderer's transient Word arguments from the frozen content."""
        return [self._block(block) for block in self.document.blocks]

    def _token(self, node: SemanticNode) -> Token:
        return _properties(self.properties[self.index.id_of(node)])

    def _inline(self, node: SemanticInline) -> Token:
        token = self._token(node)
        if isinstance(node, SemanticText):
            token.update(literal_text(node.value))
        elif isinstance(node, (SemanticRawInline, SemanticFormula)):
            token["raw"] = node.value
        elif isinstance(node, (SemanticLink, SemanticSpan)):
            if isinstance(node, SemanticLink):
                token.setdefault("attrs", {})["url"] = token.pop("_word_anchor_token", node.target)
            token["children"] = [self._inline(child) for child in node.inlines]
        elif isinstance(node, SemanticImage):
            attrs = token.setdefault("attrs", {})
            attrs["url"] = self.resources[node.resource_id] if node.resource_id else ""
            if node.width is not None or node.height is not None:
                attrs["title"] = f"docwen-size={int(node.width or 0) or ''}x{int(node.height or 0) or ''}"
            token["children"] = [literal_text(node.alt)] if node.alt else []
        return token

    def _block(self, node: SemanticBlock | SemanticListItem) -> Token:
        token = self._token(node)
        if isinstance(node, SemanticParagraph):
            if node.heading_level is not None:
                token.setdefault("attrs", {})["level"] = node.heading_level
            token["children"] = [self._inline(child) for child in node.inlines]
        elif isinstance(node, SemanticList):
            token.setdefault("attrs", {}).update(ordered=node.ordered, start=node.start)
            token["children"] = [self._block(child) for child in node.items]
        elif isinstance(node, (SemanticListItem, SemanticQuote)):
            token["children"] = [self._block(child) for child in node.blocks]
        elif isinstance(node, SemanticRaw):
            token["raw"] = node.value
        else:
            headers, columns = derive_table_header_shape(node)
            anchors = []
            for cell in node.cells:
                # The Markdown pipe-table grammar admits a single inline paragraph.
                if len(cell.blocks) != 1 or not isinstance(cell.blocks[0], SemanticParagraph):
                    raise ValueError("A Markdown table cell must have one paragraph")
                anchors.append(
                    {
                        "row": cell.row,
                        "column": cell.column,
                        "role": cell.role,
                        "row_span": cell.row_span,
                        "column_span": cell.column_span,
                        "children": [self._inline(child) for child in cell.blocks[0].inlines],
                    }
                )
            token["_document_semantics_table"] = {
                "row_count": node.row_count,
                "column_count": node.column_count,
                "header_rows": headers,
                "header_columns": columns,
                "repeat_header": node.repeat_header,
                "anchors": anchors,
            }
        return token


def freeze_markdown(
    nodes: list[Token],
    *,
    anchor_hints: Mapping[str, str] | None = None,
    resolved: Mapping[str, deque[SemanticMarkdownSource]] | None = None,
    check: Callable[[], None] | None = None,
) -> MarkdownContent:
    """Import the parser projection, preserving v3 and resolved-v4 carrier identities."""
    facets: dict[int, tuple[SemanticNode, Mapping[str, Any]]] = {}
    resources: dict[str, str] = {}
    resource_ids: dict[str, str] = {}
    occurrence = 0

    def remember[T: SemanticNode](node: T, token: Token) -> T:
        if check and len(facets) % 128 == 0:
            check()
        props = {
            k: v
            for k, v in token.items()
            if k not in {"children", "raw", "text", "_document_semantics_table", "_markdown_source", "_text_projection"}
        }
        attrs = dict(props.get("attrs", {}))
        if isinstance(node, SemanticLink) and attrs.get("url") != node.target:
            props["_word_anchor_token"] = attrs["url"]
        if isinstance(node, (SemanticLink, SemanticImage)):
            attrs.pop("url", None)
        if isinstance(node, SemanticImage) and (node.width or node.height):
            attrs.pop("title", None)
        if isinstance(node, SemanticParagraph):
            attrs.pop("level", None)
        if isinstance(node, SemanticList):
            attrs.pop("ordered", None)
            attrs.pop("start", None)
        if "attrs" in props:
            props["attrs"] = attrs
        facets[id(node)] = (node, _freeze(props))
        return node

    def inline(t: Token) -> SemanticInline:
        nonlocal occurrence
        kind = t["type"]
        children = t.get("children", [])
        raw = t.get("raw", t.get("text", ""))
        attrs = t.get("attrs", {})
        source = t.get("_markdown_source")
        node: SemanticInline
        if kind == "text":
            node = SemanticText(visible_text(t), source=source)
        elif kind == "image":
            occurrence += 1
            url = attrs.get("url", "")
            if resolved and url in resolved and resolved[url]:
                source = resolved[url].popleft()
            rid = None
            if url:
                rid = resource_ids.setdefault(url, f"resource-{len(resources) + 1}")
                resources[rid] = url
            width, height = _parse_docwen_image_size(attrs.get("title", ""))
            node = SemanticImage(
                occurrence, extract_text_content(children), rid, width or None, height or None, source=source
            )
        elif kind == "link":
            url = attrs.get("url", "")
            target = anchor_hints.get(url, url) if anchor_hints else url
            node = SemanticLink(
                "anchor" if target.startswith("#") else "external",
                target,
                tuple(inline(c) for c in children),
                source,
            )
        elif kind in {"linebreak", "softbreak"}:
            node = SemanticBreak(source)
        elif kind in {"inline_math", "block_math"}:
            node = SemanticFormula(raw, source)
        elif "children" in t:
            node = SemanticSpan(kind, tuple(inline(c) for c in children), source)
        else:
            # Format-owned references, citations and note anchors retain their
            # authenticated records, rather than being reparsed as ordinary text.
            node = SemanticRawInline(raw, kind, source)
        return remember(node, t)

    def block(t: Token, level: int) -> SemanticBlock:
        kind = t["type"]
        children = t.get("children", [])
        attrs = t.get("attrs", {})
        node: SemanticBlock
        source = t.get("_markdown_source")
        if kind == "list":
            items = tuple(
                remember(
                    SemanticListItem(
                        tuple(block(c, level + 1) for c in item.get("children", [])),
                        source=item.get("_markdown_source"),
                    ),
                    item,
                )
                for item in children
            )
            node = SemanticList(
                items, bool(attrs.get("ordered")), int(attrs.get("start", 1) or 0), level, source=source
            )
        elif kind == "block_quote":
            node = SemanticQuote(tuple(block(c, level) for c in children), source=source)
        elif kind == "table":
            meta = t["_document_semantics_table"]
            cells = tuple(
                SemanticTableCell(
                    cell["row"],
                    cell["column"],
                    (
                        SemanticParagraph(
                            tuple(inline(c) for c in cell["children"]), source=cell.get("_markdown_source")
                        ),
                    ),
                    cell["role"],
                    cell["row_span"],
                    cell["column_span"],
                    source=cell.get("_markdown_source"),
                )
                for cell in meta["anchors"]
            )
            node = SemanticTable(meta["row_count"], meta["column_count"], cells, meta["repeat_header"], source=source)
        elif kind in {"paragraph", "heading", "block_text"} or "children" in t:
            node = SemanticParagraph(
                tuple(inline(c) for c in children), attrs.get("level") if kind == "heading" else None, source=source
            )
        else:
            node = SemanticRaw(t.get("raw", t.get("text", "")), kind, source=source)
        return remember(node, t)

    document = SemanticDocument(tuple(block(node, 0) for node in nodes))
    index = index_semantic_document(document)
    return MarkdownContent(
        document,
        index,
        MappingProxyType({index.id_of(node): props for node, props in facets.values()}),
        MappingProxyType(resources),
    )
