"""Request-owned DOCX render session for Markdown semantics v3."""

from __future__ import annotations

import hashlib
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import lxml.etree as etree

from docwen_core._docx_semantics_v3_caption_groups import (
    PAIRED_CAPTION_MAP_NAMESPACE,
    PairedCaptionMapV3,
    derive_paired_caption_group,
    paired_caption_map_xml,
)
from docwen_core._docx_semantics_v3_fenced import (
    FENCED_SOURCE_MAP_NAMESPACE,
    FencedSourceBindingV3,
    FencedSourceIdentityV3,
    prove_fenced_source_paragraph,
    wrap_fenced_paragraph_payload,
    write_canonical_fenced_body_v3,
)
from docwen_core._docx_semantics_v3_fenced_map import (
    fenced_source_identity_from_mapping_v3,
    fenced_source_map_xml,
    fenced_source_mapping_v3,
)
from docwen_core._docx_semantics_v3_heading_styles import (
    HEADING_STYLE_BINDING_MAP_NAMESPACE,
    HeadingStyleBindingV3,
    capture_heading_style_binding,
    heading_style_binding_map_xml,
)
from docwen_core._docx_semantics_v3_model import (
    ANCHOR_TOPOLOGY_MAP_NAMESPACE,
    CAPTION_STYLE_BINDING_MAP_NAMESPACE,
    REFERENCE_OCCURRENCE_MAP_NAMESPACE,
    SOFT_REFERENCE_MAP_NAMESPACE,
    TARGET_MAP_NAMESPACE,
    AnchorBindingV3,
    AnchorTopologyEdgeV3,
    CaptionBindingV3,
    CaptionStyleBindingV3,
    DocxSemanticsV3Error,
    ReferenceOccurrenceIdentityV3,
    SoftReferenceIdentityV3,
    TargetBindingV3,
    derive_anchor_identity_v3,
    derive_reference_occurrence_identity_v3,
    derive_soft_reference_identity_v3,
    derive_target_identity_v3,
    require_sha256,
    require_source_id,
)
from docwen_core._docx_semantics_v3_ooxml import (
    inline_reference_sdt,
    inline_sdt,
    soft_reference_visible_text,
    wrap_direct_body_group,
    wrap_paragraph_content_with_bookmark,
)
from docwen_core._docx_semantics_v3_package import (
    inject_custom_xml_parts,
    reference_occurrence_map_xml,
    semantic_map_xml,
    soft_reference_map_xml,
)
from docwen_core._docx_semantics_v3_recovery import DocxSemanticsV3Recovery
from docwen_core._docx_semantics_v3_styles import (
    caption_style_binding_map_xml,
    prove_caption_paragraph_style,
    validate_caption_style_bindings,
)
from docwen_core._docx_semantics_v3_topology import anchor_topology_map_xml, order_ordinary_anchor_bindings
from docwen_core._docx_template_paragraphs import TemplateParagraphInventory
from docwen_core.docx_bookmarks import (
    DocxBookmarkAllocator,
    build_docx_bookmark_inventory,
)
from docwen_core.docx_caption_sequences import allocate_caption_sequence_scope
from docwen_core.docx_standalone_caption_occurrence import (
    STANDALONE_CAPTION_OCCURRENCE_MAP_NAMESPACE,
    StandaloneCaptionOccurrenceIdentity,
    derive_standalone_caption_occurrence,
    standalone_caption_occurrence_map_xml,
    wrap_standalone_caption_occurrence,
)


@dataclass(frozen=True, slots=True)
class _StandaloneCaptionBinding:
    identity: StandaloneCaptionOccurrenceIdentity
    caption_element: Any


class DocxSemanticsV3Session:
    """Request-owned renderer state, finalized only after template insertion."""

    def __init__(
        self,
        document: Any,
        *,
        source_sha256: str,
        caption_style_bindings: tuple[CaptionStyleBindingV3, ...] = (),
        standalone_caption_authority: bool = False,
    ) -> None:
        require_sha256(source_sha256)
        self._document = document
        self._source_sha256 = source_sha256
        self._caption_sequence_scope = allocate_caption_sequence_scope(document, source_sha256)
        self._standalone_caption_authority = standalone_caption_authority
        self._standalone_plan_sha256 = hashlib.sha256(
            f"docwen-direct-number-suite-caption-plan-v1\0{source_sha256}".encode()
        ).hexdigest()
        self._caption_style_bindings = (
            validate_caption_style_bindings(caption_style_bindings) if caption_style_bindings else ()
        )
        self._caption_inventory = TemplateParagraphInventory(
            document,
            {binding.resolved_style_id for binding in self._caption_style_bindings},
            "caption",
            error_type=DocxSemanticsV3Error,
        )
        self._targets: list[TargetBindingV3] = []
        self._heading_style_bindings: list[HeadingStyleBindingV3] = []
        self._anchors: list[AnchorBindingV3] = []
        self._anchor_topology_edges: tuple[AnchorTopologyEdgeV3, ...] = ()
        self._captions: list[CaptionBindingV3] = []
        self._standalone_captions: list[_StandaloneCaptionBinding] = []
        self._stable_reference_target_ids: list[str] = []
        self._reference_occurrences: list[ReferenceOccurrenceIdentityV3] = []
        self._soft_references: list[SoftReferenceIdentityV3] = []
        self._fenced_sources: list[FencedSourceBindingV3] = []
        self._owned_source_ids: set[str] = set()
        self._bookmark_allocator: DocxBookmarkAllocator | None = None
        self._finalized = False

    @property
    def caption_sequence_scope(self) -> str:
        return self._caption_sequence_scope

    @property
    def has_projection(self) -> bool:
        return bool(
            self._targets
            or self._anchors
            or self._captions
            or self._standalone_captions
            or self._reference_occurrences
            or self._soft_references
            or self._fenced_sources
        )

    def bind_fenced_source(
        self,
        paragraph: Any,
        record: FencedSourceIdentityV3 | dict[str, Any],
        *,
        logical_body: str,
    ) -> None:
        """Bind one exact authored fence occurrence to its full visible body."""

        if self._finalized:
            raise DocxSemanticsV3Error("semantic session is already finalized")
        if isinstance(record, FencedSourceIdentityV3):
            identity = fenced_source_identity_from_mapping_v3(fenced_source_mapping_v3(record))
            if identity != record:
                raise DocxSemanticsV3Error("fenced-source identity is not canonically derived")
        else:
            identity = fenced_source_identity_from_mapping_v3(record)
        if identity.source_sha256 != self._source_sha256:
            raise DocxSemanticsV3Error("fenced-source record belongs to a different source document")
        if any(item.identity.tag == identity.tag for item in self._fenced_sources):
            raise DocxSemanticsV3Error("fenced-source tag collision")
        if hashlib.sha256(logical_body.encode()).hexdigest() != identity.body_sha256:
            raise DocxSemanticsV3Error("fenced-source supplied body hash does not match its record")
        write_canonical_fenced_body_v3(paragraph._p, logical_body)
        sdt = wrap_fenced_paragraph_payload(paragraph._p, identity.tag)
        if sdt.getparent() is not paragraph._p:
            raise DocxSemanticsV3Error("fenced-source inline SDT is detached from its paragraph")
        prove_fenced_source_paragraph(paragraph._p, identity)
        self._fenced_sources.append(FencedSourceBindingV3(identity, paragraph._p))

    def bind_heading(self, paragraph: Any, target: dict[str, Any], *, heading_level: int | None = None) -> None:
        """Bind one ID-bearing Heading to its deterministic bookmark and map."""

        if self._finalized:
            raise DocxSemanticsV3Error("semantic session is already finalized")
        if target.get("kind") != "heading" or not target.get("id"):
            raise DocxSemanticsV3Error("Heading binding requires one addressable Heading target")
        identity = derive_target_identity_v3("heading", str(target["id"]))
        binding = capture_heading_style_binding(self._document, paragraph, identity.source_id, heading_level)
        self._claim_source_id(identity.source_id)
        wrap_paragraph_content_with_bookmark(
            paragraph,
            identity.bookmark_name,
            self._reserve_bookmark(identity.bookmark_name),
        )
        self._targets.append(TargetBindingV3(identity, (paragraph._p,)))
        self._heading_style_bindings.append(binding)

    def bind_paragraph_anchor(
        self,
        paragraph: Any,
        anchor: dict[str, Any],
        *,
        direct_parent_source_id: str | None = None,
    ) -> None:
        """Register one ordinary paragraph anchor without creating a bookmark."""

        if self._finalized:
            raise DocxSemanticsV3Error("semantic session is already finalized")
        if anchor.get("block_kind") != "paragraph" or not anchor.get("id"):
            raise DocxSemanticsV3Error("the current runtime slice requires an ordinary paragraph anchor")
        identity = derive_anchor_identity_v3("paragraph", str(anchor["id"]))
        if direct_parent_source_id is not None:
            require_source_id(direct_parent_source_id)
        self._claim_source_id(identity.source_id)
        self._anchors.append(AnchorBindingV3(identity, (paragraph._p,), direct_parent_source_id))

    def bind_ordinary_anchor(
        self,
        elements: tuple[Any, ...],
        anchor: dict[str, Any],
        *,
        direct_parent_source_id: str | None = None,
    ) -> None:
        """Bind a closed non-container ordinary block kind without a Word target."""

        if self._finalized:
            raise DocxSemanticsV3Error("semantic session is already finalized")
        block_kind = str(anchor.get("block_kind") or "")
        if block_kind == "fenced_block":
            block_kind = "code_block"
        if block_kind not in {
            "paragraph",
            "image",
            "table",
            "equation",
            "code_block",
            "list",
            "list_item",
            "block_quote",
            "callout",
        }:
            raise DocxSemanticsV3Error("unsupported ordinary-anchor runtime block kind")
        identity = derive_anchor_identity_v3(block_kind, str(anchor.get("id") or ""))
        if direct_parent_source_id is not None:
            require_source_id(direct_parent_source_id)
        self._claim_source_id(identity.source_id)
        self._anchors.append(AnchorBindingV3(identity, elements, direct_parent_source_id))

    def bind_caption(
        self,
        caption: Any,
        object_elements: tuple[Any, ...],
        target: dict[str, Any],
    ) -> None:
        """Bind an addressable caption target to its exact caption+object group."""

        if self._finalized:
            raise DocxSemanticsV3Error("semantic session is already finalized")
        target_id = target.get("id")
        kind = str(target.get("kind") or "")
        if kind not in {"figure", "table", "equation", "code_block"}:
            raise DocxSemanticsV3Error("unsupported caption target kind")
        if not self._caption_style_bindings:
            raise DocxSemanticsV3Error("caption binding requires the complete managed caption-style bindings")
        prove_caption_paragraph_style(caption._p, kind, self._caption_style_bindings)
        cached_number = str(target.get("number") or "")
        if not cached_number:
            raise DocxSemanticsV3Error("caption target has no cached number")
        self._caption_inventory.bind((len(self._captions), len(self._captions), kind), caption._p)
        self._captions.append(
            CaptionBindingV3(
                kind=kind,  # type: ignore[arg-type]
                caption_element=caption._p,
                object_elements=object_elements,
                source_id=str(target_id) if target_id is not None else None,
                title=str(target.get("title") or ""),
                cached_number=cached_number,
            )
        )
        standalone = not object_elements
        if standalone:
            if not self._standalone_caption_authority:
                raise DocxSemanticsV3Error("standalone caption authority is not enabled for this source route")
            target_range = target.get("declaration_range") or target.get("range")
            if not isinstance(target_range, dict):
                raise DocxSemanticsV3Error("standalone caption target has no authenticated source range")
            occurrence = derive_standalone_caption_occurrence(
                source_sha256=self._source_sha256,
                source_start=int(target_range["start"]),
                source_end=int(target_range["end"]),
                kind=kind,  # type: ignore[arg-type]
                plan_sha256=self._standalone_plan_sha256,
                enabled=True,
                target_id=str(target_id) if target_id is not None else None,
                derived_number=cached_number,
            )
            self._standalone_captions.append(_StandaloneCaptionBinding(occurrence, caption._p))
        if target_id is None:
            return
        identity = derive_target_identity_v3(kind, str(target_id))  # type: ignore[arg-type]
        self._claim_source_id(identity.source_id)
        bookmark_id = self._reserve_bookmark(identity.bookmark_name)
        self._wrap_caption_seq_with_bookmark(caption, identity.bookmark_name, bookmark_id)
        physical_elements = (
            (caption._p,)
            if standalone
            else ((*object_elements, caption._p) if identity.kind == "figure" else (caption._p, *object_elements))
        )
        self._targets.append(TargetBindingV3(identity, physical_elements))

    def render_reference(self, paragraph: Any, reference: dict[str, Any]) -> None:
        """Render one supported same-document stable or ID-less soft reference."""

        if self._finalized:
            raise DocxSemanticsV3Error("semantic session is already finalized")
        if reference.get("resolution_status") not in {"resolved", "unnumbered"}:
            raise DocxSemanticsV3Error("only resolved semantic references can be rendered")
        cached_number = str(reference.get("cached_number") or "")
        fallback_text = reference.get("fallback_text")
        if not cached_number and not fallback_text:
            raise DocxSemanticsV3Error("semantic reference has neither a number nor current title")
        selector_kind = reference.get("selector_kind")
        if selector_kind == "stable_id":
            target_id = str(reference.get("target_id") or "")
        elif selector_kind == "heading_path" and reference.get("resolved_target_id") is not None:
            target_id = str(reference["resolved_target_id"])
        else:
            target_id = ""
        if target_id and cached_number:
            target_kind = str(reference.get("resolved_kind") or "")
            target = derive_target_identity_v3(target_kind, target_id)  # type: ignore[arg-type]
            source_range = reference["range"]
            occurrence = derive_reference_occurrence_identity_v3(
                source_sha256=self._source_sha256,
                source_start=int(source_range["start"]),
                source_end=int(source_range["end"]),
                authored_token=str(reference["raw"]),
                resolved_bookmark_name=target.bookmark_name,
                cached_number=cached_number,
            )
            if any(item.tag == occurrence.tag for item in self._reference_occurrences):
                raise DocxSemanticsV3Error("reference-occurrence tag collision")
            authored_body = occurrence.authored_token[3:-2]
            _authored_selector, alias_separator, authored_alias = authored_body.partition("|")
            paragraph._p.append(
                inline_reference_sdt(
                    occurrence.tag,
                    bookmark_name=target.bookmark_name,
                    cached_number=cached_number,
                    heading_number_only=target.kind == "heading",
                    alias=authored_alias if alias_separator else None,
                )
            )
            self._reference_occurrences.append(occurrence)
            self._stable_reference_target_ids.append(target.source_id)
            return

        if selector_kind != "heading_path" and not fallback_text:
            raise DocxSemanticsV3Error("unsupported plain reference projection")
        source_range = reference["range"]
        identity = derive_soft_reference_identity_v3(
            source_sha256=self._source_sha256,
            source_start=int(source_range["start"]),
            source_end=int(source_range["end"]),
            authored_token=str(reference["raw"]),
            cached_number=cached_number,
            fallback_text=fallback_text,
        )
        if any(item.tag == identity.tag for item in self._soft_references):
            raise DocxSemanticsV3Error("soft-reference tag collision")
        paragraph._p.append(
            inline_sdt(
                identity.tag,
                soft_reference_visible_text(identity.authored_token, cached_number, identity.fallback_text),
            )
        )
        self._soft_references.append(identity)

    def finalize_document(self) -> None:
        """Wrap bound blocks after the template filler has placed them."""

        if self._finalized:
            return
        self._caption_inventory.capture(self._document)
        # An object's ordinary-anchor wrapper is the inner logical object;
        # addressable caption target wrappers then own caption + that object.
        body = self._document.element.body
        ordered, self._anchor_topology_edges = order_ordinary_anchor_bindings(body, self._anchors)
        for binding in ordered:
            owners = tuple(dict.fromkeys(self._direct_body_owner(item) for item in binding.elements))
            wrap_direct_body_group(owners, binding.identity.tag)
        for binding in self._standalone_captions:
            if binding.identity.target_id is None:
                wrap_standalone_caption_occurrence(binding.caption_element, binding.identity)
        caption_map = self._paired_caption_map()
        if caption_map is not None:
            for group in caption_map.groups:
                caption = self._captions[group.ordinal - 1]
                elements = (
                    (*caption.object_elements, caption.caption_element)
                    if caption.kind == "figure"
                    else (caption.caption_element, *caption.object_elements)
                )
                owners = tuple(dict.fromkeys(self._direct_body_owner(element) for element in elements))
                wrap_direct_body_group(owners, group.tag)
        for binding in self._targets:
            elements = tuple(self._direct_body_owner(element) for element in binding.elements)
            unique = tuple(dict.fromkeys(elements))
            wrap_direct_body_group(unique, binding.identity.tag)
        self._finalized = True

    def _paired_caption_map(self) -> PairedCaptionMapV3 | None:
        if not self._captions:
            return None
        groups = tuple(
            derive_paired_caption_group(self._source_sha256, ordinal, binding.kind)
            for ordinal, binding in enumerate(self._captions, 1)
            if binding.source_id is None and binding.object_elements
        )
        return PairedCaptionMapV3(self._source_sha256, len(self._captions), groups, self._caption_sequence_scope)

    def _direct_body_owner(self, element: Any) -> Any:
        body = self._document.element.body
        owner = element
        while owner.getparent() is not body:
            owner = owner.getparent()
            if owner is None:
                raise DocxSemanticsV3Error("v3 logical group is detached from the direct document body")
        return owner

    def write_package(self, path: str | Path) -> None:
        """Write exact target/anchor and soft-reference custom XML parts."""

        if not self._finalized:
            raise DocxSemanticsV3Error("semantic session must be finalized before package write")
        parts: list[tuple[str, bytes]] = []
        caption_map = self._paired_caption_map()
        if caption_map is not None:
            parts.append((PAIRED_CAPTION_MAP_NAMESPACE, paired_caption_map_xml(caption_map)))
        if self._heading_style_bindings:
            parts.append(
                (
                    HEADING_STYLE_BINDING_MAP_NAMESPACE,
                    heading_style_binding_map_xml(tuple(self._heading_style_bindings)),
                )
            )
        if self._targets or self._anchors:
            parts.append(
                (
                    TARGET_MAP_NAMESPACE,
                    semantic_map_xml(
                        [binding.identity for binding in self._targets],
                        [binding.identity for binding in self._anchors],
                    ),
                )
            )
        if self._anchor_topology_edges:
            parts.append(
                (
                    ANCHOR_TOPOLOGY_MAP_NAMESPACE,
                    anchor_topology_map_xml(list(self._anchor_topology_edges)),
                )
            )
        if self._fenced_sources:
            records = sorted(
                (binding.identity for binding in self._fenced_sources),
                key=lambda item: (item.source_start, item.source_end, item.tag),
            )
            parts.append((FENCED_SOURCE_MAP_NAMESPACE, fenced_source_map_xml(records)))
        if self._soft_references:
            parts.append((SOFT_REFERENCE_MAP_NAMESPACE, soft_reference_map_xml(self._soft_references)))
        if self._reference_occurrences:
            parts.append(
                (
                    REFERENCE_OCCURRENCE_MAP_NAMESPACE,
                    reference_occurrence_map_xml(self._reference_occurrences),
                )
            )
        if self._captions:
            parts.append(
                (
                    CAPTION_STYLE_BINDING_MAP_NAMESPACE,
                    caption_style_binding_map_xml(self._caption_style_bindings),
                )
            )
        if self._standalone_captions:
            parts.append(
                (
                    STANDALONE_CAPTION_OCCURRENCE_MAP_NAMESPACE,
                    standalone_caption_occurrence_map_xml([binding.identity for binding in self._standalone_captions]),
                )
            )
        if not parts:
            return
        try:
            inject_custom_xml_parts(Path(path), parts)
        except DocxSemanticsV3Error:
            raise
        except (BadZipFile, KeyError, OSError, etree.XMLSyntaxError) as exc:
            raise DocxSemanticsV3Error("failed to write the v3 semantic package projection") from exc

    def prove_package(self, path: str | Path) -> DocxSemanticsV3Recovery:
        """Reopen and authenticate the exact projection before artifact registration."""

        if not self._finalized:
            raise DocxSemanticsV3Error("semantic session must be finalized before package proof")
        package_path = Path(path)
        try:
            from docx.opc.exceptions import OpcError

            from docwen_core.docx_reader import load_docx_document as Document

            reopened = Document(str(package_path))
            self._caption_inventory.prove(reopened)
            recovery = DocxSemanticsV3Recovery.load(package_path, reopened)
        except DocxSemanticsV3Error:
            raise
        except (BadZipFile, KeyError, OSError, OpcError, ValueError, etree.XMLSyntaxError) as exc:
            raise DocxSemanticsV3Error(f"failed to reopen the v3 semantic package projection: {exc}") from exc
        expected_targets = tuple(
            sorted((binding.identity for binding in self._targets), key=lambda item: (item.kind, item.source_id))
        )
        expected_anchors = tuple(
            sorted(
                (binding.identity for binding in self._anchors),
                key=lambda item: (item.block_kind, item.source_id),
            )
        )
        expected_soft = tuple(
            sorted(self._soft_references, key=lambda item: (item.source_start, item.source_end, item.tag))
        )
        expected_occurrences = tuple(
            sorted(
                self._reference_occurrences,
                key=lambda item: (item.source_start, item.source_end, item.tag),
            )
        )
        expected_fenced_sources = tuple(
            sorted(
                (binding.identity for binding in self._fenced_sources),
                key=lambda item: (item.source_start, item.source_end, item.tag),
            )
        )
        if (
            recovery.target_identities != expected_targets
            or recovery.paired_caption_map != self._paired_caption_map()
            or recovery.heading_style_bindings
            != tuple(sorted(self._heading_style_bindings, key=lambda item: item.source_id))
            or recovery.anchor_identities != expected_anchors
            or recovery.anchor_topology_edges != self._anchor_topology_edges
            or recovery.soft_reference_identities != expected_soft
            or recovery.reference_occurrence_identities != expected_occurrences
            or recovery.fenced_source_identities != expected_fenced_sources
            or recovery.caption_style_bindings != (self._caption_style_bindings if self._captions else ())
            or recovery.stable_reference_target_ids != tuple(self._stable_reference_target_ids)
            or recovery.caption_signatures
            != tuple(
                (
                    item.kind,
                    item.source_id,
                    item.title,
                    item.cached_number,
                )
                for item in self._captions
            )
        ):
            raise DocxSemanticsV3Error("reopened v3 semantic projection differs from the render session")
        return recovery

    def _claim_source_id(self, source_id: str) -> None:
        if source_id in self._owned_source_ids:
            raise DocxSemanticsV3Error(f"duplicate semantic/anchor source ID: {source_id}")
        self._owned_source_ids.add(source_id)

    @property
    def bookmark_allocator(self) -> DocxBookmarkAllocator:
        """Share reservations with request-owned table-role writers."""

        if self._bookmark_allocator is None:
            self._bookmark_allocator = DocxBookmarkAllocator(build_docx_bookmark_inventory(self._document))
        return self._bookmark_allocator

    def _reserve_bookmark(self, bookmark_name: str) -> str:
        try:
            return self.bookmark_allocator.reserve(bookmark_name)
        except ValueError as exc:
            raise DocxSemanticsV3Error(str(exc)) from exc

    @staticmethod
    def _wrap_caption_seq_with_bookmark(
        caption: Any,
        bookmark_name: str,
        bookmark_id: str,
    ) -> None:
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        children = list(caption._p)
        begin_index = next(
            (
                index
                for index, child in enumerate(children)
                if child.find(f".//{qn('w:fldChar')}[@{qn('w:fldCharType')}='begin']") is not None
            ),
            None,
        )
        if begin_index is None:
            raise DocxSemanticsV3Error("caption target has no SEQ field")
        end_index = next(
            (
                index
                for index in range(begin_index, len(children))
                if children[index].find(f".//{qn('w:fldChar')}[@{qn('w:fldCharType')}='end']") is not None
            ),
            None,
        )
        if end_index is None:
            raise DocxSemanticsV3Error("caption target has an unterminated SEQ field")
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), bookmark_id)
        start.set(qn("w:name"), bookmark_name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), bookmark_id)
        caption._p.insert(begin_index, start)
        caption._p.insert(end_index + 2, end)
