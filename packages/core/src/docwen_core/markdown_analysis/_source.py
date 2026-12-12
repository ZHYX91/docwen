"""Authenticate exact Markdown bytes before any parsing or resource access."""

from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any

from docwen_core.markdown_extensions import MarkdownExtensions, resolve_markdown_extensions
from docwen_core.models.result import DiagnosticRange, DiagnosticSource

from ._common import MAX_SEGMENTS, MAX_SOURCE_BYTES, MarkdownAnalysisError, digest, require, valid_id


@dataclass(frozen=True, slots=True)
class SourceSegment:
    id: str
    range: DiagnosticRange
    sha256: str

    def to_dict(self) -> dict[str, Any]:
        return {"id": self.id, "range": self.range.to_dict(), "sha256": self.sha256}


@dataclass(frozen=True, slots=True)
class MarkdownSource:
    text: str
    source: DiagnosticSource
    segments: tuple[SourceSegment, ...]


def decode_source(data: bytes, *, input_id: str, sha256: str, source_segments: object) -> MarkdownSource:
    """Use scalar offsets, including the first BOM, CR and LF. Never search for segment breaks."""
    require(type(data) is bytes and len(data) <= MAX_SOURCE_BYTES, "source_size_invalid")
    require(valid_id(input_id) and digest(data) == sha256, "source_identity_invalid")
    try:
        text = data.decode("utf-8", errors="strict")
    except UnicodeDecodeError as exc:
        raise MarkdownAnalysisError("source_encoding_invalid") from exc

    code = "source_segments_invalid"
    if not isinstance(source_segments, (list, tuple)) or not 1 <= len(source_segments) <= MAX_SEGMENTS:
        raise MarkdownAnalysisError(code)
    segments: list[SourceSegment] = []
    cursor = 0
    for index, item in enumerate(source_segments, start=1):
        if not isinstance(item, Mapping) or set(item) != {"id", "range", "sha256"}:
            raise MarkdownAnalysisError(code)
        span = item["range"]
        if not isinstance(span, Mapping) or set(span) != {"start", "end"}:
            raise MarkdownAnalysisError(code)
        start, end = span["start"], span["end"]
        if type(start) is not int or type(end) is not int:
            raise MarkdownAnalysisError(code)
        if index > 1:
            require(text.startswith("\n\n", cursor), code)
            cursor += 2
        require(item["id"] == f"s{index}" and start == cursor <= end <= len(text), code)
        part_hash = sha256 if len(source_segments) == 1 and end == len(text) else digest(text[start:end].encode())
        require(item["sha256"] == part_hash, "source_segment_digest_invalid")
        segments.append(SourceSegment(item["id"], DiagnosticRange(start, end), part_hash))
        cursor = end
    require(cursor == len(text), code)
    return MarkdownSource(text, DiagnosticSource(input_id, sha256), tuple(segments))


def resolve_input_extensions(markdown_extensions: object, config: object) -> MarkdownExtensions:
    """Preserve sparse declarations; execution can repeat this check against its own snapshot."""
    if not isinstance(markdown_extensions, Mapping) or set(markdown_extensions) != {"input"}:
        raise MarkdownAnalysisError("markdown_extensions_invalid")
    try:
        return resolve_markdown_extensions({"markdown_extensions": markdown_extensions}, config, direction="input")
    except ValueError as exc:
        raise MarkdownAnalysisError("markdown_extensions_invalid") from exc
