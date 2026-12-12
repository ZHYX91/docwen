"""Source and occurrence contracts shared by Markdown analysis and bound conversion."""

from ._analysis import (
    Consumption,
    MarkdownAnalysis,
    RequestKind,
    RequestSyntax,
    ResourceOccurrence,
    ResourceRequest,
    build_analysis,
)
from ._bindings import ResourceBinding, validate_bindings
from ._common import (
    BINDING_SCHEMA,
    GRAMMAR,
    MAX_ANALYSIS_BYTES,
    MAX_BINDING_BYTES,
    MAX_REQUESTS,
    MAX_SEGMENTS,
    MAX_SOURCE_BYTES,
    MAX_TARGET_LENGTH,
    REQUEST_SCHEMA,
    MarkdownAnalysisError,
    canonical_json_bytes,
)
from ._source import MarkdownSource, SourceSegment, decode_source, resolve_input_extensions

__all__ = [
    "BINDING_SCHEMA",
    "GRAMMAR",
    "MAX_ANALYSIS_BYTES",
    "MAX_BINDING_BYTES",
    "MAX_REQUESTS",
    "MAX_SEGMENTS",
    "MAX_SOURCE_BYTES",
    "MAX_TARGET_LENGTH",
    "REQUEST_SCHEMA",
    "Consumption",
    "MarkdownAnalysis",
    "MarkdownAnalysisError",
    "MarkdownSource",
    "RequestKind",
    "RequestSyntax",
    "ResourceBinding",
    "ResourceOccurrence",
    "ResourceRequest",
    "SourceSegment",
    "build_analysis",
    "canonical_json_bytes",
    "decode_source",
    "resolve_input_extensions",
    "validate_bindings",
]
