"""Analyze exactly the Markdown and fields selected by a verified DOCX snapshot."""

from __future__ import annotations

import re
from bisect import bisect_right
from collections import deque
from collections.abc import Callable, Mapping
from dataclasses import asdict, replace
from functools import cache
from hashlib import sha256
from io import BytesIO
from typing import Any
from zipfile import BadZipFile, ZipFile

from yaml.nodes import MappingNode, ScalarNode, SequenceNode

from docwen_core.docx_package_parts import DocxPackageParts, DocxPartError
from docwen_core.docx_reader import load_docx_document
from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links import InlineImageBudget, escape_markdown_source_literal, process_markdown_links
from docwen_core.links.resource_occurrences import BodyEdit, body_edits, resource_occurrences
from docwen_core.markdown_analysis import (
    MAX_REQUESTS,
    Consumption,
    MarkdownAnalysis,
    MarkdownAnalysisError,
    MarkdownSource,
    ResourceOccurrence,
    build_analysis,
    canonical_json_bytes,
    resolve_input_extensions,
)
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.result import DiagnosticRange
from docwen_core.text.heading_numbering import HeadingCleanupRules, HeadingFormatter, resolve_heading_numbering_scheme
from docwen_core.yaml_tools import read_front_matter, yaml_front_matter_end
from docwen_plugin_markdown.common_utils import add_md_numbering, remove_md_numbering
from docwen_plugin_markdown.gongwen_fields import (
    gongwen_review_notes,
    validate_attachment_placeholders,
    validate_review_placeholders,
)
from docwen_plugin_markdown.runtime_semantics_v3 import (
    RuntimeSemanticsV3InvariantError,
    RuntimeSemanticsV3Plan,
    RuntimeSemanticsV3Unsupported,
    apply_runtime_semantics_v3,
)
from docwen_plugin_markdown.template_errors import TemplatePackageError
from docwen_plugin_markdown.template_policy import (
    template_attachment_alignment,
    template_gongwen_fields_enabled,
    template_list_separator,
)
from docwen_plugin_markdown.to_docx.bibliography import validate_bibliography_placement
from docwen_plugin_markdown.to_docx.consumption import (
    fill_title,
    heading_policy,
    merge_mode,
    request_link_config,
    template_fields,
    template_has_body,
)
from docwen_plugin_markdown.yaml_processor import BODY_PLACEHOLDER_ALIASES


def load_snapshot(data: bytes, cancellation_check: Callable[[], None] | None = None) -> Any:
    """Use the runtime's approved bytes for both package inspection and loading."""
    stream = BytesIO(data)
    try:
        with ZipFile(stream) as archive:
            DocxPackageParts.from_package(archive).stories()
        stream.seek(0)
        return load_docx_document(stream, cancel_check=cancellation_check)
    except (BadZipFile, DocxPartError, OSError, KeyError, ValueError) as exc:
        raise TemplatePackageError("DOCX template package is unreadable") from exc


def _digest(value: object) -> str:
    return sha256(canonical_json_bytes(value)).hexdigest()


def _field_requests(
    text: str,
    doc: Any,
    config: object,
    fields: Mapping[str, list[Any]],
    extensions: MarkdownExtensions,
    links: LinkRuntimeConfig,
    check: Callable[[], None] | None,
) -> tuple[dict[str, object], list[ResourceOccurrence]]:
    """Preserve YAML scalar ownership. Never search across fields or resolve aliases."""
    front = read_front_matter(text)
    nodes = {}
    if front and front.mapping:
        nodes = {k.value: (k, v) for k, v in front.mapping.value if isinstance(k, ScalarNode)}
    original = front.properties() if front else {}
    values = fill_title(original, fields, "source")
    if template_gongwen_fields_enabled(config):
        validate_attachment_placeholders(doc, fields)
        validate_review_placeholders(doc, fields, gongwen_review_notes(values))
    selection: dict[str, object] = {}
    requests: list[ResourceOccurrence] = []

    def scan(node: Any, lower: int, depth: int) -> None:
        if depth > 128 or node.start_mark.index < lower:
            raise MarkdownAnalysisError("field_source_ambiguous")
        if isinstance(node, SequenceNode):
            for child in node.value:
                scan(child, node.start_mark.index, depth + 1)
        elif isinstance(node, MappingNode):
            for key, child in node.value:
                scan(child, key.end_mark.index, depth + 1)
        elif isinstance(node, ScalarNode) and node.tag == "tag:yaml.org,2002:str" and "[[" in node.value:
            assert front is not None
            items = resource_occurrences(
                node.value,
                segment_id="s1",
                offset=0,
                extensions=extensions,
                link_config=links,
                field=True,
                cancellation_check=check,
            )
            if not items:
                return
            start = node.start_mark.index
            raw = front.payload[start : node.end_mark.index]
            index = raw.find(node.value)
            if index < 0 or raw.find(node.value, index + 1) >= 0:
                raise MarkdownAnalysisError("field_source_ambiguous")
            delta = front.payload_start + start + index
            for item in items:
                requests.append(
                    replace(item, range=_shift(item.range, delta), target_range=_shift(item.target_range, delta))
                )
            if len(requests) > MAX_REQUESTS:
                raise MarkdownAnalysisError("request_limit_exceeded")

    for name, paragraphs in fields.items():
        if name in BODY_PLACEHOLDER_ALIASES or name not in values:
            continue
        locations = [(str(p.part.partname), p._p.getroottree().getpath(p._p)) for p in paragraphs]
        if name not in original or original[name] != values[name]:
            selection[name] = ("fallback", locations)
            continue
        if not front or name not in nodes:
            raise MarkdownAnalysisError("field_source_ambiguous")
        key, node = nodes[name]
        selection[name] = (
            front.payload_start + node.start_mark.index,
            front.payload_start + node.end_mark.index,
            locations,
        )
        if links.non_embed_wiki_mode in {"hyperlink", "resolve"}:
            scan(node, key.end_mark.index, 0)
    return selection, requests


def _shift(span: DiagnosticRange, delta: int) -> DiagnosticRange:
    return DiagnosticRange(span.start + delta, span.end + delta)


def _restore_ranges(
    source: str,
    projected: str,
    offset: int,
    items: tuple[ResourceOccurrence, ...],
    *,
    edits: tuple[tuple[int, int, int], ...] = (),
) -> list[ResourceOccurrence]:
    """Invert parser edits or numbering prefixes. Verify every span against the original."""
    if not items or projected == source:
        return list(items)
    starts = [offset]
    deltas = [0]
    if edits:
        for _, end, delta in edits:
            starts.append(offset + end + delta)
            deltas.append(-delta)
    else:
        # Only heading prefixes can change here. Preserve authored CR, LF and CRLF.
        lines = re.compile(r"[^\r\n]*(?:\r\n|\r|\n|$)")
        for before, after in zip(lines.finditer(source), lines.finditer(projected), strict=True):
            if before.group() == after.group():
                continue
            left, right = before.group(), after.group()
            tail = 0
            while tail < min(len(left), len(right)) and left[-tail - 1] == right[-tail - 1]:
                tail += 1
            starts.append(offset + after.end() - tail)
            deltas.append(before.end() - after.end())

    @cache
    def restore(span: DiagnosticRange) -> DiagnosticRange:
        delta = deltas[bisect_right(starts, span.start) - 1]
        result = _shift(span, delta)
        if (
            result.start < offset
            or source[result.start - offset : result.end - offset] != projected[span.start - offset : span.end - offset]
        ):
            raise MarkdownAnalysisError("numbered_source_ambiguous")
        return result

    return [
        replace(
            item,
            range=restore(item.range),
            target_range=restore(item.target_range),
            definition_range=restore(item.definition_range) if item.definition_range else None,
        )
        for item in items
    ]


def take_note_slice(text: str, start: int, end: int, pending: deque[BodyEdit]) -> str:
    """Consume only fully contained note indents using original shielded coordinates."""
    chunks = []
    while pending and pending[0].start < end:
        edit = pending.popleft()
        if not edit.note_indent or edit.start < start or edit.end > end:
            raise MarkdownAnalysisError("bound_source_changed")
        chunks.extend((text[start : edit.start], edit.replacement))
        start = edit.end
    chunks.append(text[start:end])
    return "".join(chunks)


def _merge_note_indents(text: str, fixed: list[BodyEdit], indents: list[BodyEdit]) -> list[BodyEdit]:
    """Keep one edit per owner, normalizing only the lines it reproduces."""
    pending = deque(indents)
    result = []
    for owner in fixed:
        while pending and pending[0].start < owner.start:
            result.append(pending.popleft())
        if pending and pending[0].start < owner.end:
            normalized = take_note_slice(text, owner.start, owner.end, pending)
            # Removed labels and extracted addresses discard their source
            # indentation. Escaped comments and kept labels retain the lines.
            if owner.replacement == escape_markdown_source_literal(text[owner.start : owner.end]):
                owner = replace(owner, replacement=escape_markdown_source_literal(normalized))
        result.append(owner)
    result.extend(pending)
    return result


def segment_edits(
    plan: RuntimeSemanticsV3Plan,
    extensions: MarkdownExtensions,
    links: LinkRuntimeConfig,
    check: Callable[[], None] | None,
    *,
    segment_id: str,
    cleanup_rules: HeadingCleanupRules | None,
    note_indents: dict[int, int] | None = None,
) -> list[BodyEdit]:
    """Classify source owners on exactly the same shielded segment in both phases."""
    from docwen_plugin_markdown.mistune_extensions import parse_markdown_text
    from docwen_plugin_markdown.navigation_links import DocxNavigationLinks
    from docwen_plugin_markdown.to_docx.notes import NoteWritebackError, extract_notes_from_ast, normalize_note_syntax
    from docwen_plugin_markdown.to_docx.numbering_comments import NumberingProvenance, annotate_numbering_prefixes

    text = plan.shielded_source

    front = yaml_front_matter_end(text)
    unused: list[tuple[int, int]] = []
    continuations: list[tuple[int, int]] = []
    if "[^" in text and "]:" in text:
        try:
            normalize_note_syntax(
                text[front:],
                typed_endnotes=extensions.typed_endnotes,
                unused_ranges=unused,
                continuation_ranges=continuations,
            )
        except NoteWritebackError as exc:
            raise MarkdownAnalysisError("source_semantics_invalid") from exc

    def headings(fixed: list[BodyEdit]) -> set[str]:
        # The renderer strips generated numbering when matching a title, but
        # accepts both the original and cleaned spelling of a removed prefix.
        chunks = []
        cursor = 0
        for edit in _merge_note_indents(text, fixed, indents):
            chunks.extend((text[cursor : edit.start], edit.replacement))
            cursor = edit.end
        chunks.append(text[cursor:])
        source = "".join(chunks).removeprefix("\ufeff")
        provenance = NumberingProvenance(source)
        if cleanup_rules is not None:
            source = remove_md_numbering(
                source,
                rules=cleanup_rules,
                extended_headings=extensions.extended_headings,
                structural_tables=extensions.structural_tables,
                removed_prefix_marker=provenance.mark_removed,
            )
        navigation = DocxNavigationLinks(links, allow_implicit=True)
        navigation.begin_segment(segment_id)
        marked = source if extensions.captions_references else navigation.mark_heading_ids(source, extensions)
        body = process_markdown_links(
            marked[yaml_front_matter_end(source) :],
            "",
            link_config=links,
            target_format="docx",
            include_front_matter=False,
            heading_labels_only=True,
            hyperlink_projection=navigation.issue,
            protect_source_comments=True,
            extended_headings=extensions.extended_headings,
            structural_tables=extensions.structural_tables,
            cancellation_check=check,
        )
        try:
            body = normalize_note_syntax(body, typed_endnotes=extensions.typed_endnotes)
            body, prefixes, _ = provenance.prepare_source(
                body, extended_headings=extensions.extended_headings, structural_tables=extensions.structural_tables
            )
            nodes = parse_markdown_text(body, extensions=extensions, consume_initial_bom=False)
            annotate_numbering_prefixes(nodes, prefixes, comments=False)
            nodes = apply_runtime_semantics_v3(nodes, plan)
        except (NoteWritebackError, RuntimeSemanticsV3Unsupported, RuntimeSemanticsV3InvariantError) as exc:
            raise MarkdownAnalysisError("source_semantics_invalid") from exc
        navigation.attach_heading_ids(nodes)
        navigation.end_segment(nodes)
        nodes, _ = extract_notes_from_ast(nodes)
        return {key for owner, key in navigation.unique_headings(nodes) if owner == segment_id}

    # Keep note indentation in the source. A synthetic quote would create a
    # new container inside a label continued from the note's first line.
    widths = {a + front: b - a for a, b in continuations}
    if note_indents is not None:
        note_indents.update(widths)
    indents = [
        BodyEdit(a + front, b + front, "  ", note_indent=True)
        for a, b in continuations
        if b - a >= 4 or "\t" in text[a + front : b + front]
    ]
    edits = body_edits(
        text,
        note_indents=widths,
        extensions=extensions,
        link_config=links,
        unused_notes=[(a + front, b + front) for a, b in unused],
        heading_keys=headings,
        cancellation_check=check,
    )
    return _merge_note_indents(text, edits, indents)


def _mask_omissions(text: str, edits: list[BodyEdit]) -> str:
    if not edits:
        return text
    parts = []
    cursor = 0
    for edit in edits:
        if edit.note_indent:
            continue
        mask = re.sub(r"[^\r\n]", ".", text[edit.start : edit.end])
        parts.extend((text[cursor : edit.start], mask))
        cursor = edit.end
    return "".join((*parts, text[cursor:]))


def analyze_markdown(
    source: MarkdownSource,
    *,
    options: Mapping[str, object],
    config: object,
    template_bytes: bytes,
    cancellation_check: Callable[[], None] | None = None,
    numbering_registry: object = None,
    heading_cleanup_rules: HeadingCleanupRules = (),
    locale: str = "",
) -> MarkdownAnalysis:
    """Freeze resource consumption without opening any attachment or host path."""
    if cancellation_check:
        cancellation_check()
    extensions = resolve_input_extensions(options.get("markdown_extensions"), config)
    doc = load_snapshot(template_bytes, cancellation_check)
    body = template_has_body(doc)
    validate_bibliography_placement(doc, None)
    fields = template_fields(doc)
    plans = ()
    if body:
        from docwen_plugin_markdown.to_docx.segments import validate_segments

        plans = validate_segments(
            source,
            extensions,
            consumer_profile="number_suite_direct" if extensions.captions_references else "frozen_v3",
            cancellation_check=cancellation_check,
        )
        if any(plan.analysis.has_errors for plan in plans):
            raise MarkdownAnalysisError("source_semantics_invalid")
    heading = heading_policy(options, config)
    links = request_link_config(config)
    scheme = None
    if body and heading.add:
        scheme = resolve_heading_numbering_scheme(heading.scheme, numbering_registry)
        if heading.mode == "word_native":
            from docwen_core.text.numbering_word_adapter import translate_scheme

            if translate_scheme(scheme).verdict == "unsupported":
                raise MarkdownAnalysisError("unsupported_numbering")
    effective = {
        "locale": options.get("locale", locale),
        "heading_merge_mode": merge_mode(options, {}),
        "remove_numbering": heading.remove,
        "add_numbering": heading.add,
        "numbering_scheme": heading.scheme,
        "heading_numbering_render_mode": heading.mode,
    }
    policy: dict[str, object] = {
        "version": 1,
        "body": body,
        "declared": {k: options[k] for k in effective if k in options},
        "effective": effective,
        "scheme": _digest(scheme) if scheme else None,
        "cleanup": [(pattern.pattern, pattern.flags, level) for _, pattern, level in heading_cleanup_rules],
        "links": {k: v for k, v in asdict(links).items() if k != "search_dirs"},
        "gongwen": template_gongwen_fields_enabled(config),
        "separator": template_list_separator(config),
        "alignment": template_attachment_alignment(config),
    }
    occurrences: list[ResourceOccurrence] = []
    inline_budget = InlineImageBudget()
    formatter = HeadingFormatter(scheme) if scheme and heading.mode == "text" else None
    for index, segment in enumerate(source.segments):
        if cancellation_check:
            cancellation_check()
        offset = segment.range.start
        text = source.text[offset : segment.range.end]
        plan = plans[index] if plans else None
        shielded = plan.shielded_source if plan else text
        remove_numbering = heading.remove or (heading.add and heading.mode == "word_native")
        note_indents: dict[int, int] = {}
        visible = (
            _mask_omissions(
                shielded,
                segment_edits(
                    plan,
                    extensions,
                    links,
                    cancellation_check,
                    segment_id=segment.id,
                    note_indents=note_indents,
                    cleanup_rules=heading_cleanup_rules if remove_numbering else None,
                ),
            )
            if plan
            else shielded
        )
        projected = visible
        if body and remove_numbering:
            projected = remove_md_numbering(
                projected,
                rules=heading_cleanup_rules,
                extended_headings=extensions.extended_headings,
                structural_tables=extensions.structural_tables,
            )
        if formatter is not None:
            projected = add_md_numbering(
                projected,
                formatter,
                extended_headings=extensions.extended_headings,
                structural_tables=extensions.structural_tables,
            )
        selected = []
        if segment.id == "s1":
            selection, selected = _field_requests(projected, doc, config, fields, extensions, links, cancellation_check)
            policy["fields"] = selection
        if body:
            if note_indents and visible != projected:
                # Heading numbering shifts subsequent line starts but preserves
                # physical line endings and the actual indentation of notes.
                newline = re.compile(r"\r\n?|\n")
                note_indents = {
                    after.end(): note_indents[before.end()]
                    for before, after in zip(newline.finditer(visible), newline.finditer(projected), strict=True)
                    if before.end() in note_indents
                }
            items = resource_occurrences(
                projected,
                note_indents=note_indents,
                segment_id=segment.id,
                inline_budget=inline_budget,
                offset=offset,
                extensions=extensions,
                link_config=links,
                cancellation_check=cancellation_check,
            )
            selected.extend(items)
        restored = _restore_ranges(visible, projected, offset, tuple(selected))
        if plan and plan.edits:
            restored = _restore_ranges(text, shielded, offset, tuple(restored), edits=plan.edits)
        occurrences.extend(restored)
        if len(occurrences) > MAX_REQUESTS:
            raise MarkdownAnalysisError("request_limit_exceeded")
    occurrences.sort(key=lambda item: item.range.start)
    policy["actions"] = [
        (
            item.segment_id,
            item.kind,
            item.syntax,
            item.range.start,
            item.range.end,
            item.target_range.start,
            item.target_range.end,
        )
        for item in occurrences
    ]
    consumption = Consumption(
        str(options.get("template_name", "")), sha256(template_bytes).hexdigest(), _digest(policy)
    )
    return build_analysis(source, extensions=extensions, consumption=consumption, occurrences=occurrences)
