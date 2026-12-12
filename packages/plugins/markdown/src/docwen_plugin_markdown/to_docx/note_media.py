"""Word note media use their owning story's relationships, never the body's."""

from __future__ import annotations

from typing import Any

from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.text.paragraph import CT_P
from docx.parts.story import StoryPart
from docx.text.paragraph import Paragraph

from docwen_plugin_markdown.renderer_inlines import _render_image
from docwen_plugin_markdown.to_docx.notes import (
    _BASE_ENDNOTES_XML,
    _BASE_FOOTNOTES_XML,
    _NOTE_SPECS,
    NoteContext,
    NoteMedia,
)


class _NoteStory(StoryPart):
    """Adapt python-docx's opaque Part while retaining the template's original XML and rels."""

    def __init__(self, owner: Part, document: Any):
        assert owner.package is not None
        super().__init__(owner.partname, owner.content_type, parse_xml(owner.blob), owner.package)
        self.owner = owner
        self.document = document
        self._next = super().next_id

    @property
    def next_id(self) -> int:
        # New note paragraphs are appended atomically only after Document.save().
        result = self._next
        self._next += 1
        return result

    def relate_to(self, target: Part | str, reltype: str, is_external: bool = False) -> str:
        return self.owner.relate_to(target, reltype, is_external)


def bind_note_media(ctx: NoteContext, document: Any, renderer: Any, warnings: list[tuple[str, str]]) -> None:
    if ctx.flattened_blocks:
        warnings.append(("MD2DOCX-NOTE-BLOCK-FALLBACK", "Unsupported note block layout was flattened to paragraphs."))

    def writer(kind: str, path: str, reltype: str, content_type: str, base: bytes) -> NoteMedia:
        story: _NoteStory | None = None

        def append(parent: Any, child: dict[str, Any]) -> None:
            nonlocal story
            if story is None:
                try:
                    owner = document.part.part_related_by(reltype)
                except KeyError:
                    owner = Part(PackURI("/" + path), content_type, base, document.part.package)
                    document.part.relate_to(owner, reltype)
                story = _NoteStory(owner, document)
            element = OxmlElement("w:p")
            assert isinstance(element, CT_P)
            paragraph = Paragraph(element, story)
            if child["type"] == "image":
                _render_image(paragraph, child, renderer, inline=True)
                if not element.xpath(".//w:drawing"):
                    warnings.append(("MD2DOCX-NOTE-IMAGE-FALLBACK", f"An image in a {kind} could not be embedded."))
            else:
                renderer.add_hyperlink(paragraph, child.get("attrs", {}).get("url", ""), child.get("children", []))
                if not element.xpath(".//w:hyperlink"):
                    warnings.append(
                        ("MD2DOCX-NOTE-LINK-FALLBACK", f"A link in a {kind} was rendered as plain content.")
                    )
            parent.extend(element)

        return append

    for (kind, path, _, reltype, content_type), base in zip(
        _NOTE_SPECS, (_BASE_FOOTNOTES_XML, _BASE_ENDNOTES_XML), strict=True
    ):
        ctx.media[kind] = writer(kind, path, reltype, content_type, base)
