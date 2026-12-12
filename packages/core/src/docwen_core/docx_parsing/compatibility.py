"""Word markup compatibility shared by table geometry, blocks and inline content."""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from docwen_core.docx_parsing.xml_ns import NS_M, NS_MC, NSMAP_WPV

ALTERNATE_CONTENT = f"{{{NS_MC}}}AlternateContent"
_CHOICE = f"{{{NS_MC}}}Choice"
_FALLBACK = f"{{{NS_MC}}}Fallback"
_SUPPORTED = {
    *NSMAP_WPV.values(),
    NS_M,
    "http://schemas.microsoft.com/office/word/2010/wordml",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
}


def compatible_branches(element: Any) -> Iterator[Any]:
    """Yield supported Choices in document order, then compatibility Fallbacks."""
    for branch in element.iterchildren(_CHOICE):
        if all(branch.nsmap.get(prefix) in _SUPPORTED for prefix in branch.get("Requires", "").split()):
            yield branch
    yield from element.iterchildren(_FALLBACK)
