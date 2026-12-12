"""Combine independently parsed Markdown snapshots without widening source authority."""

from bisect import bisect_right
from collections.abc import Callable
from dataclasses import replace
from typing import Any

from docwen_core.docx_semantics_v3 import (
    derive_anchor_identity_v3,
    derive_fenced_source_identity_v3,
    derive_target_identity_v3,
    fenced_source_identity_from_mapping_v3,
    fenced_source_mapping_v3,
)
from docwen_core.links.resource_occurrences import validate_container_depth
from docwen_core.markdown_analysis import MarkdownAnalysisError, MarkdownSource, SourceSegment
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.result import DiagnosticRange
from docwen_plugin_markdown.runtime_semantics_v3 import (
    RuntimeSemanticsV3Plan,
    SemanticConsumerProfile,
    prepare_runtime_semantics_v3,
)

type Location = tuple[str, int, int]


class SegmentError(MarkdownAnalysisError):
    """Stable error with authenticated global source locations, never authored text."""

    def __init__(self, code: str, *locations: Location) -> None:
        super().__init__(code)
        self.locations = locations


def shielded_range(plan: RuntimeSemanticsV3Plan, span: DiagnosticRange) -> DiagnosticRange:
    """Translate a local resource interval only if the whole interval survived shielding."""
    index = bisect_right(plan.edits, span.start, key=lambda edit: edit[1])
    if index < len(plan.edits) and plan.edits[index][0] < span.end:
        raise MarkdownAnalysisError("shielded_resource_overlap")
    delta = plan.edits[index - 1][2] if index else 0
    return DiagnosticRange(span.start + delta, span.end + delta)


def _global_plan(
    plan: RuntimeSemanticsV3Plan, source: MarkdownSource, segment: SourceSegment
) -> RuntimeSemanticsV3Plan:
    """Keep parser edits local, but publish only whole-document evidence and identities."""
    if len(source.segments) == 1:
        return plan
    base = segment.range.start
    fences = {}
    for record in plan.analysis.projection["fenced_sources"]:
        local = fenced_source_identity_from_mapping_v3(record)
        identity = derive_fenced_source_identity_v3(
            source_sha256=source.source.sha256,
            source_start=base + local.source_start,
            source_end=base + local.source_end,
            block_sha256=local.block_sha256,
            body_sha256=local.body_sha256,
            fence_character=local.fence_character,
            opening_length=local.opening_length,
            opening_prefix=local.opening_prefix,
            info=local.info,
            opening_eol=local.opening_eol,
            body_prefixes=local.body_prefixes,
            closing_state=local.closing_state,
            closing_length=local.closing_length,
            closing_prefix=local.closing_prefix,
            closing_suffix=local.closing_suffix,
            closing_eol=local.closing_eol,
        )
        fences[local.tag] = fenced_source_mapping_v3(identity)

    def rebase(value: Any) -> Any:
        if isinstance(value, list):
            return [rebase(item) for item in value]
        if not isinstance(value, dict):
            return value
        if value.keys() == {"start", "end"}:
            return {"start": base + value["start"], "end": base + value["end"]}
        if value.get("tag") in fences:
            return fences[value["tag"]]
        return {key: source.source.to_dict() if key == "source" else rebase(item) for key, item in value.items()}

    analysis = replace(
        plan.analysis,
        projection=rebase(plan.analysis.projection),
        diagnostics=tuple(rebase(item) for item in plan.analysis.diagnostics),
        literal_ranges=tuple(
            replace(span, start=base + span.start, end=base + span.end) for span in plan.analysis.literal_ranges
        ),
    )
    return replace(plan, analysis=analysis, markers=tuple(replace(m, payload=rebase(m.payload)) for m in plan.markers))


def validate_segments(
    source: MarkdownSource,
    extensions: MarkdownExtensions,
    *,
    heading_number_provider: Callable[[str, int], str] | None = None,
    consumer_profile: SemanticConsumerProfile = "frozen_v3",
    cancellation_check: Callable[[], None] | None = None,
) -> tuple[RuntimeSemanticsV3Plan, ...]:
    """Reject collisions and fences that could consume a subsequent rendered block."""
    ids: dict[str, Location] = {}
    tags: dict[str, Location] = {}
    plans = []
    pending: Location | None = None
    for segment in source.segments:
        if cancellation_check:
            cancellation_check()
        text = source.text[segment.range.start : segment.range.end]
        validate_container_depth(text, extensions, cancellation_check)
        local = prepare_runtime_semantics_v3(
            text,
            input_id=source.source.input_id,
            extensions=extensions,
            consumer_profile=consumer_profile,
            heading_number_provider=heading_number_provider,
        )
        if pending and text[local.body_start :].strip():
            raise SegmentError("segment_unclosed_fence", pending)
        plan = _global_plan(local, source, segment)
        plans.append(plan)
        projection = plan.analysis.projection
        for item in (*projection["targets"], *projection["anchors"]):
            if not item.get("id"):
                continue
            span = item.get("id_range", item["range"])
            location = (segment.id, span["start"], span["end"])
            if "block_kind" in item:
                kind = item["block_kind"]
                identity = derive_anchor_identity_v3("code_block" if kind == "fenced_block" else kind, item["id"])
            else:
                identity = derive_target_identity_v3(item["kind"], item["id"])
            if identity.source_id in ids:
                raise SegmentError("segment_duplicate_source_id", ids[identity.source_id], location)
            if identity.tag in tags:
                raise SegmentError("segment_duplicate_tag", tags[identity.tag], location)
            ids[identity.source_id] = tags[identity.tag] = location
        for record in projection["fenced_sources"]:
            if record["closing_state"] != "omitted_eof":
                continue
            fence = fenced_source_identity_from_mapping_v3(record)
            # An unquoted blank line ends a quotation. Indentation alone cannot
            # prove that the next recovered block won't continue a list item.
            if ">" in fence.opening_prefix or source.text[fence.source_end : segment.range.end].strip():
                continue
            start = fence.source_start + len(fence.opening_prefix)
            pending = (segment.id, start, start + fence.opening_length)
    return tuple(plans)
