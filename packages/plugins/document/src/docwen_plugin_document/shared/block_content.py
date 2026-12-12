"""Select native Word block and inline occurrences without detaching XML from its part."""

from __future__ import annotations

from collections.abc import Callable, Iterable, Iterator
from typing import Any

from docx.oxml.ns import qn

from docwen_core.docx_parsing.compatibility import ALTERNATE_CONTENT, compatible_branches
from docwen_core.docx_parsing.xml_ns import NS_V

_WRAPPERS = {qn(name) for name in ("w:sdt", "w:sdtContent", "w:customXml", "w:ins", "w:moveTo")}
_BLOCKS = {qn("w:p"), qn("w:tbl")}
_UNSUPPORTED = {
    qn("w:altChunk"): ("DOCX-ALTCHUNK-UNSUPPORTED", "Imported document content was omitted from Markdown."),
    qn("w:object"): ("DOCX-OBJECT-UNSUPPORTED", "An embedded object and its preview were omitted from Markdown."),
    qn("w:sym"): ("DOCX-SYMBOL-UNSUPPORTED", "A font-specific symbol was omitted from Markdown."),
}
UNSUPPORTED_INLINE = frozenset((qn("w:object"), qn("w:sym")))
_INLINE_CONTENT = {
    qn(tag)
    for tag in (
        "w:tab",
        "w:br",
        "w:cr",
        "w:noBreakHyphen",
        "w:softHyphen",
        "w:footnoteReference",
        "w:endnoteReference",
        "w:tbl",
        "m:oMath",
        "m:oMathPara",
        "a:blip",
    )
} | {f"{{{NS_V}}}imagedata"}


def _has_inline_content(node: Any) -> bool:
    if node.tag in _UNSUPPORTED:
        # A preview inside an opaque object is not a renderable picture.
        return False
    if node.tag in _INLINE_CONTENT:
        return True
    if node.tag == qn("w:t"):
        return bool(node.text)
    if node.tag in (qn("w:del"), qn("w:moveFrom"), qn("w:rPr")):
        return False
    if node.tag == ALTERNATE_CONTENT:
        return any(_has_inline_content(branch) for branch in compatible_branches(node))
    return any(_has_inline_content(child) for child in node)


def inline_children(parent: Any, missing: Callable[[Any], None] | None = None) -> Iterator[Any]:
    """Resolve compatibility before visiting text or media, independently of output settings."""
    for child in (parent,) if parent.tag == ALTERNATE_CONTENT else parent:
        if child.tag != ALTERNATE_CONTENT:
            yield child
            continue
        for branch in compatible_branches(child):
            if _has_inline_content(branch):
                yield from inline_children(branch, missing)
                break
        else:
            if missing:
                missing(child)


def unsupported_content(element: Any, part: str) -> tuple[str, str, str]:
    """Describe the selected occurrence without resolving its relationship."""
    if element.tag == ALTERNATE_CONTENT:
        code = "DOCX-BLOCK-ALTERNATE-UNSUPPORTED"
        message = "No supported block content was available in the alternate representations."
    else:
        code, message = _UNSUPPORTED[element.tag]
        if next(element.iterancestors(qn("w:txbxContent")), None) is not None:
            code = "DOCX-TEXTBOX-UNSUPPORTED"
    return code, message, f"{part}:{element.getroottree().getpath(element)}"


def block_children(
    elements: Iterable[Any],
    missing: Callable[[Any], None] | None = None,
    *,
    paragraphs_only: bool = False,
) -> Iterator[Any]:
    """Choose one usable branch before reading relationships, images or numbering."""
    for element in elements:
        if element.tag in _BLOCKS:
            yield element
        elif element.tag in _UNSUPPORTED:
            if missing:
                missing(element)
        elif element.tag in _WRAPPERS:
            yield from block_children(element, missing, paragraphs_only=paragraphs_only)
        elif element.tag == ALTERNATE_CONTENT:
            for branch in compatible_branches(element):
                # Do not publish diagnostics from a discarded Choice.
                losses: list[Any] = []
                selected = tuple(block_children(branch, losses.append, paragraphs_only=paragraphs_only))
                if selected and (not paragraphs_only or any(block.tag == qn("w:p") for block in selected)):
                    if missing:
                        for loss in losses:
                            missing(loss)
                    yield from selected
                    break
            else:
                if missing:
                    missing(element)
