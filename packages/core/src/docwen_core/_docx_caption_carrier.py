"""Private structural proof for captionable DOCX carrier objects."""

from __future__ import annotations

from typing import Any

from docwen_core._docx_semantics_v3_fenced import FENCED_SOURCE_TAG_PREFIX
from docwen_core._docx_semantics_v3_model import DocxSemanticsV3Error
from docwen_core._docx_semantics_v3_ooxml import inline_sdt, sdt_tag
from docwen_core._docx_semantics_v3_topology import logical_group_elements

_MATH_NAMESPACE = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_RESOURCELESS_IMAGE_TAG = "docwen-resource-less-image:v1"


def captionable_logical_elements(
    elements: tuple[Any, ...], *, allow_resource_less_image: bool = False
) -> tuple[Any, ...]:
    """Return a proven native table, image, equation, or fenced-code carrier.

    Semantic caption kind is intentionally absent: a Figure may describe a
    native table composite.  Paragraph carriers still require private physical
    evidence, so an ordinary paragraph cannot become a caption object merely
    because it was placed in a target wrapper.
    """

    from docx.oxml.ns import qn

    logical = logical_group_elements(elements)
    if len(logical) == 1 and logical[0].tag == qn("w:tbl"):
        return logical
    if not logical or any(item.tag != qn("w:p") for item in logical):
        raise DocxSemanticsV3Error("caption target has no supported captionable object")

    if len(logical) == 1 and (
        logical[0].find(f".//{qn('w:drawing')}") is not None
        or logical[0].find(f".//{qn('w:pict')}") is not None
        or logical[0].find(f".//{{{_MATH_NAMESPACE}}}oMath") is not None
        or logical[0].find(f".//{{{_MATH_NAMESPACE}}}oMathPara") is not None
        or (allow_resource_less_image and resource_less_image_marker(logical[0]) is not None)
    ):
        return logical
    if all(_has_fenced_source_carrier(item) for item in logical):
        return logical
    raise DocxSemanticsV3Error("caption paragraph carrier lacks image, equation, or fenced-code evidence")


def _has_fenced_source_carrier(paragraph: Any) -> bool:
    from docx.oxml.ns import qn

    return any((sdt_tag(item) or "").startswith(FENCED_SOURCE_TAG_PREFIX) for item in paragraph.iter(qn("w:sdt")))


def append_resource_less_image_marker(paragraph: Any) -> None:
    """Mark an authenticated image owner whose source supplied no resource bytes."""
    paragraph._p.append(inline_sdt(_RESOURCELESS_IMAGE_TAG, ""))


def resource_less_image_marker(paragraph: Any) -> Any | None:
    """Recognize the exact empty inline carrier in an otherwise empty paragraph."""
    from docx.oxml.ns import qn

    if paragraph.tag != qn("w:p"):
        return None
    children = [child for child in paragraph if child.tag != qn("w:pPr")]
    if len(children) != 1:
        return None
    marker = children[0]
    if marker.tag != qn("w:sdt") or sdt_tag(marker) != _RESOURCELESS_IMAGE_TAG:
        return None
    if [child.tag for child in marker] != [qn("w:sdtPr"), qn("w:sdtContent")]:
        return None
    [properties, content] = marker
    if [child.tag for child in properties] != [qn("w:tag")]:
        return None
    if len(content) != 1 or content[0].tag != qn("w:r") or len(content[0]) != 1:
        return None
    text = content[0][0]
    return marker if text.tag == qn("w:t") and not text.text and not len(text) else None


__all__ = ["append_resource_less_image_marker", "captionable_logical_elements", "resource_less_image_marker"]
