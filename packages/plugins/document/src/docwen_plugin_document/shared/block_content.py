"""Select native Word block and inline occurrences without detaching XML from its part."""

from __future__ import annotations

from collections.abc import Callable, Iterable, Iterator
from typing import Any

from docx.oxml.ns import qn

from docwen_core.docx_parsing.xml_ns import NS_M, NS_MC, NSMAP_WPV

_ALTERNATE = f"{{{NS_MC}}}AlternateContent"
_CHOICE = f"{{{NS_MC}}}Choice"
_FALLBACK = f"{{{NS_MC}}}Fallback"
_WRAPPERS = {qn(name) for name in ("w:sdt", "w:sdtContent", "w:customXml", "w:ins", "w:moveTo")}
_BLOCKS = {qn("w:p"), qn("w:tbl")}
_SUPPORTED = {
    *NSMAP_WPV.values(),
    NS_M,
    "http://schemas.microsoft.com/office/word/2010/wordml",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
}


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
} | {f"{{{NSMAP_WPV['v']}}}imagedata"}


def _compatible_branches(element: Any) -> Iterator[Any]:
    for branch in element.iterchildren(_CHOICE):
        if all(branch.nsmap.get(prefix) in _SUPPORTED for prefix in branch.get("Requires", "").split()):
            yield branch
    yield from element.iterchildren(_FALLBACK)


def _has_inline_content(node: Any) -> bool:
    if node.tag in _INLINE_CONTENT:
        return True
    if node.tag == qn("w:t"):
        return bool(node.text)
    if node.tag in (qn("w:del"), qn("w:moveFrom"), qn("w:rPr")):
        return False
    if node.tag == _ALTERNATE:
        return any(_has_inline_content(branch) for branch in _compatible_branches(node))
    return any(_has_inline_content(child) for child in node)


def inline_children(parent: Any, missing: Callable[[Any], None] | None = None) -> Iterator[Any]:
    """Resolve compatibility before visiting text or media, independently of output settings."""
    for child in (parent,) if parent.tag == _ALTERNATE else parent:
        if child.tag != _ALTERNATE:
            yield child
            continue
        for branch in _compatible_branches(child):
            if _has_inline_content(branch):
                yield from inline_children(branch, missing)
                break
        else:
            if missing:
                missing(child)


def unsupported_alternate(element: Any, part: str) -> tuple[str, str, str]:
    return (
        "DOCX-BLOCK-ALTERNATE-UNSUPPORTED",
        "No supported block content was available in the alternate representations.",
        f"{part}:{element.getroottree().getpath(element)}",
    )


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
        elif element.tag in _WRAPPERS:
            yield from block_children(element, missing, paragraphs_only=paragraphs_only)
        elif element.tag == _ALTERNATE:
            for branch in _compatible_branches(element):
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
