"""Turn parser-selected occurrences into one deterministic, source-bound request file."""

import re
from collections.abc import Iterable
from dataclasses import dataclass
from itertools import islice
from typing import Any, Literal

from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.result import DiagnosticRange, DiagnosticSource

from ._common import (
    GRAMMAR,
    MAX_ANALYSIS_BYTES,
    MAX_REQUESTS,
    MAX_SOURCE_BYTES,
    MAX_TARGET_LENGTH,
    REQUEST_SCHEMA,
    MarkdownAnalysisError,
    canonical_json_bytes,
    digest,
    require,
    valid_digest,
)
from ._source import MarkdownSource, SourceSegment

type RequestKind = Literal["image", "wiki_navigation", "wiki_embed"]
type RequestSyntax = Literal["inline", "full", "collapsed", "shortcut", "wiki"]


@dataclass(frozen=True, slots=True)
class Consumption:
    template_id: str
    template_sha256: str
    policy_sha256: str

    def __post_init__(self) -> None:
        require(
            type(self.template_id) is str
            and re.fullmatch(r"template\.docx\.[0-9a-f]{64}", self.template_id) is not None
            and valid_digest(self.template_sha256)
            and valid_digest(self.policy_sha256),
            "consumption_invalid",
        )

    def to_dict(self) -> dict[str, str]:
        return {
            "template_id": self.template_id,
            "template_sha256": self.template_sha256,
            "policy_sha256": self.policy_sha256,
        }


@dataclass(frozen=True, slots=True)
class ResourceOccurrence:
    """Selected by the existing parser and template projection. All spans are global."""

    segment_id: str
    kind: RequestKind
    syntax: RequestSyntax
    range: DiagnosticRange
    target_range: DiagnosticRange
    target: str
    definition_range: DiagnosticRange | None = None
    reference_prefixes: tuple[int, ...] = ()
    definition_prefixes: tuple[int, ...] = ()


@dataclass(frozen=True, slots=True, kw_only=True)
class ResourceRequest(ResourceOccurrence):
    id: str
    token_sha256: str

    def to_dict(self) -> dict[str, Any]:
        value = {
            "id": self.id,
            "segment_id": self.segment_id,
            "kind": self.kind,
            "syntax": self.syntax,
            "range": self.range.to_dict(),
            "target_range": self.target_range.to_dict(),
            "target": self.target,
            "token_sha256": self.token_sha256,
        }
        if self.definition_range is not None:
            value["definition_range"] = self.definition_range.to_dict()
            value["reference_prefixes"] = list(self.reference_prefixes)
            value["definition_prefixes"] = list(self.definition_prefixes)
        return value


@dataclass(frozen=True, slots=True)
class MarkdownAnalysis:
    source: DiagnosticSource
    consumption: Consumption
    extensions: MarkdownExtensions
    segments: tuple[SourceSegment, ...]
    requests: tuple[ResourceRequest, ...]

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema": REQUEST_SCHEMA,
            "grammar": GRAMMAR,
            "source": self.source.to_dict(),
            "consumption": self.consumption.to_dict(),
            "markdown_extensions": {"input": self.extensions.to_dict()},
            "source_segments": [segment.to_dict() for segment in self.segments],
            "requests": [request.to_dict() for request in self.requests],
        }

    def to_bytes(self) -> bytes:
        data = canonical_json_bytes(self.to_dict())
        require(len(data) <= MAX_ANALYSIS_BYTES, "analysis_size_exceeded")
        return data

    @property
    def sha256(self) -> str:
        return digest(self.to_bytes())


def _inside(span: object, owner: DiagnosticRange) -> bool:
    return (
        isinstance(span, DiagnosticRange)
        and type(span.start) is int
        and type(span.end) is int
        and owner.start <= span.start < span.end <= owner.end
    )


def _check_occurrence(item: object, segments: dict[str, DiagnosticRange]) -> None:
    if not isinstance(item, ResourceOccurrence) or type(item.segment_id) is not str:
        raise MarkdownAnalysisError("occurrence_invalid")
    owner = segments.get(item.segment_id)
    if owner is None or not _inside(item.range, owner):
        raise MarkdownAnalysisError("occurrence_range_invalid")
    require(item.kind in ("image", "wiki_navigation", "wiki_embed"), "occurrence_kind_invalid")
    require(item.syntax in ("inline", "wiki", "full", "collapsed", "shortcut"), "occurrence_syntax_invalid")
    require(item.kind == "image" or item.syntax == "wiki", "occurrence_syntax_invalid")
    require(
        type(item.target) is str
        and 0 < len(item.target) <= MAX_TARGET_LENGTH
        and not re.search(r"[\x00-\x1f\x7f\ud800-\udfff]", item.target),
        "occurrence_target_invalid",
    )
    if item.syntax in ("full", "collapsed", "shortcut"):
        definition = item.definition_range
        require(
            definition is not None and _inside(definition, owner) and _inside(item.target_range, definition),
            "definition_range_invalid",
        )
    else:
        require(item.definition_range is None and _inside(item.target_range, item.range), "target_range_invalid")
        require(item.reference_prefixes == () and item.definition_prefixes == (), "unexpected_reference_prefixes")


def build_analysis(
    source: MarkdownSource,
    *,
    extensions: MarkdownExtensions,
    consumption: Consumption,
    occurrences: Iterable[ResourceOccurrence],
) -> MarkdownAnalysis:
    """Assign IDs only after validation; shared definitions are allowed, overlapping tokens are not."""
    require(type(consumption) is Consumption, "consumption_invalid")
    require(
        type(extensions) is MarkdownExtensions and all(type(v) is bool for v in extensions.to_dict().values()),
        "markdown_extensions_invalid",
    )
    items = list(islice(occurrences, MAX_REQUESTS + 1))
    require(len(items) <= MAX_REQUESTS, "request_limit_exceeded")
    segments = {segment.id: segment.range for segment in source.segments}
    for item in items:
        _check_occurrence(item, segments)
    items.sort(key=lambda item: (item.range.start, item.range.end, item.kind))

    # A definition may serve many requests, but cannot double as an active token.
    resolved: dict[DiagnosticRange, tuple[DiagnosticRange, str, tuple[int, ...]]] = {}
    # Count the repeated wire cost before copying shared definition arrays into dictionaries.
    prefix_bytes = 0
    for item in items:
        if item.definition_range is not None:
            for widths in (item.reference_prefixes, item.definition_prefixes):
                require(type(widths) is tuple, "reference_prefixes_invalid")
                require(len(widths) * 2 <= MAX_ANALYSIS_BYTES - prefix_bytes, "analysis_size_exceeded")
                require(
                    all(type(n) is int and 0 <= n <= MAX_SOURCE_BYTES for n in widths), "reference_prefixes_invalid"
                )
                prefix_bytes += len(canonical_json_bytes(widths))
                require(prefix_bytes <= MAX_ANALYSIS_BYTES, "analysis_size_exceeded")
            destination = (item.target_range, item.target, item.definition_prefixes)
            require(
                resolved.setdefault(item.definition_range, destination) == destination, "definition_target_conflict"
            )
    definitions = sorted(resolved, key=lambda span: (span.start, span.end))
    cursor = 0
    for span in definitions:
        require(span.start >= cursor, "definition_overlap")
        cursor = span.end

    requests: list[ResourceRequest] = []
    cursor = definition_index = 0
    target_bytes = prefix_bytes
    for index, item in enumerate(items, start=1):
        start, end = item.range.start, item.range.end
        require(start >= cursor, "occurrence_overlap")
        cursor = end
        while definition_index < len(definitions) and definitions[definition_index].end <= start:
            definition_index += 1
        require(
            definition_index == len(definitions) or definitions[definition_index].start >= end, "definition_overlap"
        )
        # Prevent repeated references to a long target from inflating serialization without bound.
        target_bytes += len(item.target.encode())
        require(target_bytes <= MAX_ANALYSIS_BYTES, "analysis_size_exceeded")
        requests.append(
            ResourceRequest(
                segment_id=item.segment_id,
                kind=item.kind,
                syntax=item.syntax,
                range=item.range,
                target_range=item.target_range,
                target=item.target,
                definition_range=item.definition_range,
                reference_prefixes=item.reference_prefixes,
                definition_prefixes=item.definition_prefixes,
                id=f"r{index}",
                token_sha256=digest(source.text[start:end].encode()),
            )
        )
    analysis = MarkdownAnalysis(source.source, consumption, extensions, source.segments, tuple(requests))
    analysis.to_bytes()
    return analysis
