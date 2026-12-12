"""Read visible DOCX content once into ordered blocks with native source addresses."""

from __future__ import annotations

import hashlib
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, cast

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from docwen_core.docx_parsing.document_semantics import DocxSemanticTableMetadata, extract_semantic_table_metadata
from docwen_core.docx_parsing.format_features import detect_paragraph_style_type
from docwen_core.docx_parsing.list_processing import detect_list_item
from docwen_core.docx_parsing.style_properties import resolve_run_formatting
from docwen_core.docx_parsing.table_extraction import DocxTableLayout, docx_table_layout
from docwen_core.models.semantic_document import (
    SemanticBlock,
    SemanticBookmark,
    SemanticBreak,
    SemanticDocument,
    SemanticDocxSource,
    SemanticFormula,
    SemanticImage,
    SemanticInline,
    SemanticLink,
    SemanticList,
    SemanticListItem,
    SemanticParagraph,
    SemanticQuote,
    SemanticRaw,
    SemanticRepeatHeader,
    SemanticTable,
    SemanticTableCell,
    SemanticTableCellRole,
    SemanticText,
)
from docwen_plugin_document.shared.block_content import block_children, inline_children, unsupported_alternate
from docwen_plugin_document.shared.markdown_runs import render_paragraph_runs

_BOX = qn("w:txbxContent")
_UNSUPPORTED_EMBEDS = (qn("w:altChunk"), qn("w:object"))
_PICTURES = (qn("a:blip"), "{urn:schemas-microsoft-com:vml}imagedata")


def _shape_payload(element: Any, paragraph: Any = None) -> Iterator[Any]:
    """Resolve one representation before assigning pictures to their paragraph."""
    if element.tag in _PICTURES:
        yield element
    elif element.tag == _BOX:
        if any(
            child.tag in _PICTURES
            or child.tag in _UNSUPPORTED_EMBEDS
            or child.tag in (qn("w:t"), qn("w:tbl"), qn("m:oMath"))
            for child in element.iter()
        ):
            yield element
    elif element.tag in (qn("w:del"), qn("w:moveFrom")) or (
        element.tag == qn("w:r") and paragraph is not None and resolve_run_formatting(element, paragraph).hidden
    ):
        return
    else:
        for child in inline_children(element):
            yield from _shape_payload(child, paragraph)


def picture_click(node: Any) -> Any | None:
    """Return the click action on this drawing, scoped to its paragraph."""
    for container in node.iterancestors():
        if container.tag == qn("w:p"):
            break
        if container.tag in (qn("wp:inline"), qn("wp:anchor")):
            return container.find(f"{qn('wp:docPr')}/{qn('a:hlinkClick')}")
    return None


def visible_pictures(element: Any) -> Iterator[Any]:
    if element.tag == qn("w:sdt"):
        yield element
    else:
        yield from (node for node in _shape_payload(element) if node.tag in _PICTURES)


class DocxFlow:
    """Project floating boxes after their anchor, retaining part-local relationships."""

    def __init__(self, doc: Any, diagnostics: list[tuple[str, str, str]]):
        self.doc = doc
        self.diagnostics = diagnostics
        self.parts = {doc.element: str(doc.part.partname)}
        self.paragraphs: dict[int, Any] = {}
        self._bind(doc.element.body, doc)

    def _bind(self, root: Any, owner: Any) -> None:
        for node in root.iter(qn("w:p")):
            self.paragraphs[id(node)] = Paragraph(node, owner)

    def _boxes(self, node: Any) -> Iterator[Any]:
        if node.find(".//" + _BOX) is None:
            return
        para = self.paragraphs[id(node)]
        for box in _shape_payload(node, para):
            if box.tag != _BOX:
                continue
            tree = box.getroottree()
            location = f"{para.part.partname}:{tree.getpath(box)}"
            self.diagnostics.append(
                ("DOCX-TEXTBOX-LAYOUT", "Floating textbox projected in reading order without page layout.", location)
            )
            for embed in box.iter(*_UNSUPPORTED_EMBEDS):
                if next(embed.iterancestors(_BOX)) is not box:
                    continue
                self.diagnostics.append(
                    (
                        "DOCX-TEXTBOX-UNSUPPORTED",
                        "Embedded object or alternate content in a textbox could not be projected.",
                        f"{para.part.partname}:{tree.getpath(embed)}",
                    )
                )
            yield from self.blocks(box)

    def _missing_branch(self, element: Any) -> None:
        self.diagnostics.append(unsupported_alternate(element, self.parts[element.getroottree().getroot()]))

    def blocks(self, elements: Iterable[Any]) -> Iterator[Any]:
        for node in block_children(elements, self._missing_branch):
            yield node
            if node.tag == qn("w:p"):
                yield from self._boxes(node)

    def _page_boxes(self, story: Any) -> Iterator[Any]:
        for node in block_children(story, self._missing_branch):
            if node.tag == qn("w:p"):
                yield from self._boxes(node)
            elif node.find(".//" + _BOX) is not None:
                for anchor in docx_table_layout(node).anchors:
                    if anchor.element is not None:
                        yield from self._page_boxes(anchor.element)

    def body(self, elements: Iterable[Any]) -> Iterator[Any]:
        yield from self.blocks(elements)
        # Repeated page furniture has no unique anchor in a continuous document.
        for relation in self.doc.part.rels.values():
            if relation.is_external or relation.reltype not in (RT.HEADER, RT.FOOTER):
                continue
            part = relation.target_part
            root = part.element
            if root in self.parts or root.find(".//" + _BOX) is None:
                continue
            self.parts[root] = str(part.partname)
            self._bind(root, part)
            yield from self._page_boxes(root)


def leaves(blocks: tuple[SemanticBlock, ...]) -> Iterator[SemanticParagraph | SemanticRaw | SemanticTable]:
    for block in blocks:
        if isinstance(block, SemanticQuote):
            yield from leaves(block.blocks)
        elif isinstance(block, SemanticList):
            for item in block.items:
                yield from leaves(item.blocks)
        else:
            yield block


def cell_leaves(
    blocks: tuple[SemanticBlock, ...], bullet: str, prefix: str = ""
) -> Iterator[tuple[SemanticParagraph | SemanticRaw | SemanticTable, str]]:
    """Keep block markers visible when a pipe table requires a single physical line."""
    for block in blocks:
        if isinstance(block, SemanticQuote):
            yield from cell_leaves(block.blocks, bullet, prefix + "> ")
        elif isinstance(block, SemanticList):
            for ordinal, item in enumerate(block.items, block.start):
                marker = f"{ordinal}. " if block.ordered else bullet + " "
                for index, (leaf, indent) in enumerate(cell_leaves(item.blocks, bullet)):
                    yield leaf, prefix + (marker if not index else "&nbsp;" * len(marker)) + indent
        else:
            yield block, prefix


def images(block: SemanticBlock, path: tuple[str, ...] = ()) -> Iterator[tuple[SemanticImage, tuple[str, ...]]]:
    def inline_images(inlines: tuple[SemanticInline, ...]) -> Iterator[SemanticImage]:
        for inline in inlines:
            if isinstance(inline, SemanticImage):
                yield inline
            elif isinstance(inline, SemanticLink):
                yield from inline_images(inline.inlines)

    if isinstance(block, SemanticParagraph):
        for item in inline_images(block.inlines):
            yield item, path
    elif isinstance(block, SemanticTable):
        for cell in block.cells:
            for child in leaves(cell.blocks):
                yield from images(child, (*path, f"R{cell.row + 1}C{cell.column + 1}"))


@dataclass
class _OpenList:
    number: str
    level: int
    kind: str
    items: list[list[SemanticBlock]] = field(default_factory=list)

    def freeze(self, numbering: Any) -> SemanticList:
        definition = numbering.lookup(self.number, self.level)
        return SemanticList(
            tuple(SemanticListItem(tuple(item)) for item in self.items),
            ordered=self.kind == "ordered",
            start=definition.start if definition else 1,
            level=self.level,
            numbering_id=self.number,
        )


def resolve_table_metadata(
    node: Any,
    geometry: DocxTableLayout,
    verified_roles: tuple[int, int] | None,
    diagnostics: list[tuple[str, str, str]],
    part_uri: str,
) -> DocxSemanticTableMetadata:
    """Keep native and default header hints only when they respect whole cells."""
    metadata = extract_semantic_table_metadata(node, verified_roles=verified_roles)
    rows, columns, repeat = metadata.header_rows, metadata.header_columns, metadata.repeat_header
    for anchor in geometry.anchors:
        if anchor.element is None:  # Omitted intervals can be split at a role boundary.
            continue
        row_conflict = anchor.row < rows < anchor.row + anchor.row_span
        column_conflict = anchor.column < columns < anchor.column + anchor.column_span
        if not (row_conflict or column_conflict):
            continue
        location = f"{part_uri}:{node.getroottree().getpath(anchor.element)}"
        if verified_roles is not None:
            raise ValueError(f"Verified table header boundary crosses a merged cell at {location}")
        if row_conflict:
            rows, repeat = 0, "inherit"
        if column_conflict:
            columns = 0
        axis = "row and column" if row_conflict and column_conflict else "row" if row_conflict else "column"
        diagnostics.append(
            (
                "DOCX-TABLE-HEADER-CONFLICT",
                f"Ignored inferred header {axis} roles crossing a merged cell. Mark whole rows or columns as headers.",
                location,
            )
        )
    return DocxSemanticTableMetadata(rows, columns, repeat)


class DocxContent:
    """The native binding is only for specialist OOXML formatting and recovery."""

    def __init__(
        self,
        path: str,
        flow: DocxFlow,
        numbering: Any,
        converter: Any,
        picture: Callable[[Any, Any, int, SemanticDocxSource, Any, str], SemanticImage],
        check: Callable[[], None],
    ):
        with Path(path).open("rb") as stream:
            self.digest = hashlib.file_digest(stream, "sha256").hexdigest()
        self.flow = flow
        self.paragraphs = flow.paragraphs
        self.numbering = numbering
        self.converter = converter
        self.picture = picture
        self.check = check
        self.occurrence = 0
        self._paths: dict[Any, tuple[int, ...]] = dict.fromkeys(flow.parts, ())
        self._native: dict[int, Any] = {}
        self.table_metadata: dict[Any, DocxSemanticTableMetadata] = {}
        self._order = 0
        self._bookmarks: dict[str, str] = {}

    def source(self, node: Any, rel: str | None = None) -> SemanticDocxSource:
        trail = []
        ancestor = node
        while ancestor not in self._paths:
            trail.append(ancestor)
            ancestor = ancestor.getparent()
            if ancestor is None:
                raise ValueError("DOCX content detached from its source part")
        for descendant in reversed(trail):
            prefix = self._paths[ancestor]
            for position, child in enumerate(ancestor):
                self._paths[child] = (*prefix, position)
            ancestor = descendant
        self._order += 1
        return SemanticDocxSource(
            "document", self.digest, self.flow.parts[node.getroottree().getroot()], self._paths[node], self._order, rel
        )

    def native(self, block: SemanticBlock | SemanticTableCell) -> Any:
        return self._native[id(block)]

    def read(self, elements: Iterable[Any]) -> SemanticDocument:
        from docwen_core.models.semantic_document import index_semantic_document

        document = SemanticDocument(self._blocks(elements))
        self.index = index_semantic_document(document)
        return document

    def _blocks(self, elements: Iterable[Any], depth: int = 0) -> tuple[SemanticBlock, ...]:
        blocks: list[SemanticBlock] = []
        stack: list[_OpenList] = []

        def flush() -> None:
            nested = stack.pop().freeze(self.numbering)
            if stack:
                stack[-1].items[-1].append(nested)
            else:
                blocks.append(nested)

        for node in elements:
            self.check()
            key = None
            block: SemanticBlock
            if node.tag == qn("w:tbl"):
                block = self._table(node, depth)
                continuation = self.converter._table_has_extra_list_indent(node)
            else:
                para = self.paragraphs[id(node)]
                number, level, kind = detect_list_item(para, self.numbering)
                if number and kind and level is not None:
                    key = (number, level, kind)
                continuation = self.converter._is_list_continuation_paragraph(para)
                authored = self.converter._semantic_v3_recovery.render_fenced_source(node)
                block = (
                    SemanticRaw(authored, "fence", self.source(node))
                    if authored is not None
                    else self._paragraph(node, para)
                )
            self._native[id(block)] = node
            owners = self.converter._semantic_v3_recovery.ordinary_anchor_groups(node)
            kinds = [g.anchor.block_kind for g in owners]
            quote_depth = sum(kind in {"block_quote", "callout"} for kind in kinds)
            if isinstance(block, SemanticParagraph):
                style, depth_value = detect_paragraph_style_type(
                    para, config=self.converter._request_policy.style_detector
                )
                if style == "quote":
                    quote_depth = max(quote_depth, depth_value if isinstance(depth_value, int) else 1)
            if (
                key
                and quote_depth
                and "list" in kinds
                and kinds.index("list")
                < next((i for i, x in enumerate(kinds) if x in {"block_quote", "callout"}), len(kinds))
            ):
                number, level, kind = key
                definition = self.numbering.lookup(number, level)
                block = SemanticList(
                    (SemanticListItem((block,)),),
                    kind == "ordered",
                    definition.start if definition else 1,
                    level,
                    number,
                )
                key = None
            for _ in range(quote_depth):
                block = SemanticQuote((block,))
            if key is not None:
                number, level, kind = key
                while stack and (
                    stack[-1].level > level
                    or (stack[-1].level == level and (stack[-1].number != number or stack[-1].kind != kind))
                ):
                    flush()
                if not stack or stack[-1].level < level:
                    stack.append(_OpenList(number, level, kind))
                stack[-1].items.append([block])
            elif stack and continuation:
                stack[-1].items[-1].append(block)
            else:
                while stack:
                    flush()
                blocks.append(block)
        while stack:
            flush()
        return tuple(blocks)

    def drawing_inlines(self, parent: Any, element: Any, part: Any, linked: bool = False) -> tuple[SemanticInline, ...]:
        inlines: list[SemanticInline] = []
        for item in visible_pictures(element):
            self.check()
            click = picture_click(item)
            target = ""
            origin = None
            if click is not None:
                key = click.get(qn("r:id"))
                relation = part.rels.get(key)
                if not linked and relation is not None and relation.is_external and relation.reltype == RT.HYPERLINK:
                    target = relation.target_ref
                    origin = self.source(click, key)
                if not target:
                    self.flow.diagnostics.append(
                        (
                            "DOCX-IMAGE-LINK-UNSUPPORTED",
                            "The drawing click action could not be projected as a separate hyperlink.",
                            f"{part.partname}:{click.getroottree().getpath(click)}",
                        )
                    )
            rel = item.get(qn("r:embed")) or item.get(qn("r:link")) or item.get(qn("r:id"))
            self.occurrence += 1
            image = self.picture(parent, item, self.occurrence, self.source(item, rel), part, target)
            if target:
                inlines.append(SemanticLink("external" if ":" in target else "host", target, (image,), origin))
            else:
                inlines.append(image)
        return tuple(inlines)

    def note_drawing(self, element: Any, part: Any) -> SemanticParagraph:
        root = element.getroottree().getroot()
        self.flow.parts[root] = str(part.partname)
        self._paths[root] = ()
        parent = next(element.iterancestors(qn("w:p")))
        linked = next(element.iterancestors(qn("w:hyperlink")), None) is not None
        return SemanticParagraph(self.drawing_inlines(parent, element, part, linked))

    def _paragraph(self, node: Any, para: Any) -> SemanticParagraph:
        source = self.source(node)
        inlines: list[SemanticInline] = []
        links: list[tuple[int, str, SemanticDocxSource]] = []

        def observe(kind: str, element: Any, value: str) -> None:
            if kind == "unsupported_alternate":
                self.flow.diagnostics.append(
                    (
                        "DOCX-INLINE-ALTERNATE-UNSUPPORTED",
                        "No supported inline content was available in the alternate representations.",
                        f"{para.part.partname}:{element.getroottree().getpath(element)}",
                    )
                )
                return
            if kind == "end_link":
                start, target, origin = links.pop()
                if len(inlines) > start and not links:
                    label = tuple(inlines[start:])
                    del inlines[start:]
                    inlines.append(
                        SemanticLink(
                            "anchor" if target.startswith("#") else "external" if ":" in target else "host",
                            target,
                            label,
                            origin,
                        )
                    )
                return
            origin = self.source(element, element.get(qn("r:id")))
            if kind == "link":
                links.append((len(inlines), value, origin))
            elif kind == "text":
                props = element.find(qn("w:rPr"))

                def enabled(name: str) -> bool:
                    prop = props.find(qn(name)) if props is not None else None
                    return prop is not None and prop.get(qn("w:val")) not in {"0", "false", "off"}

                style = props.find(qn("w:rStyle")) if props is not None else None
                inlines.append(
                    SemanticText(
                        value,
                        style.get(qn("w:val")) if style is not None else None,
                        enabled("w:b"),
                        enabled("w:i"),
                        origin,
                    )
                )
            elif kind == "break":
                inlines.append(SemanticBreak(origin))
            elif kind == "formula":
                inlines.append(SemanticFormula(value, origin))
            elif kind in {"bookmarkStart", "bookmarkEnd"}:
                key = element.get(qn("w:id"), "")
                if kind == "bookmarkStart":
                    self._bookmarks[key] = element.get(qn("w:name"), "")
                if name := self._bookmarks.get(key):
                    inlines.append(SemanticBookmark(name, "start" if kind == "bookmarkStart" else "end", origin))

        def drawing(element: Any) -> str:
            selected = self.drawing_inlines(node, element, para.part, bool(links))
            inlines.extend(selected)
            return ""

        render_paragraph_runs(
            para,
            preserve_formatting=False,
            escape_literal_text=False,
            syntax_config=self.converter._syntax_for_rendering(),
            navigation=self.converter._heading_navigation,
            observe_inline=observe,
            image_renderer=drawing,
        )
        return SemanticParagraph(
            tuple(inlines),
            self.converter._semantic_v3_recovery.heading_level(node)
            or self.converter._get_outline_level(node, paragraph=para)
            or self.converter._heading_level_from_style(para.style.name if para.style else ""),
            para.style.name if para.style else None,
            source,
        )

    def _table(self, node: Any, depth: int) -> SemanticTable:
        if depth > 16:
            raise ValueError("DOCX table nesting exceeds 16 levels")
        source = self.source(node)
        geometry = docx_table_layout(node, check_cancelled=self.check)
        metadata = resolve_table_metadata(
            node, geometry, self.converter._table_role_overrides.get(node), self.flow.diagnostics, source.part_uri
        )
        self.table_metadata[node] = metadata
        cells = []
        for anchor in geometry.anchors_for_headers(metadata.header_columns):
            row, col, cell, width = anchor.row, anchor.column, anchor.element, anchor.column_span
            role: SemanticTableCellRole = "data"
            if row < metadata.header_rows:
                role = "corner_header" if col < metadata.header_columns else "column_header"
            elif col < metadata.header_columns:
                role = "row_header"
            origin = self.source(cell) if cell is not None else None
            blocks = self._blocks(self.flow.blocks(cell), depth + 1) if cell is not None else ()
            item = SemanticTableCell(row, col, blocks, role, anchor.row_span, width, origin)
            self._native[id(item)] = cell
            cells.append(item)
        return SemanticTable(
            geometry.row_count,
            geometry.column_count,
            tuple(cells),
            cast(SemanticRepeatHeader, metadata.repeat_header),
            source=source,
        )
