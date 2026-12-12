"""Request-scoped image materialization before Markdown parsing.

All functions operate on raw markdown text **before** mistune parsing. Any
rewrite that is presentation-oriented must leave literal source regions intact;
source-semantic recovery binds those regions before the generic Markdown parser
runs.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Mapping
from pathlib import Path
from typing import Any
from urllib.parse import quote, unquote

from docwen_core.links import (
    RESOURCELESS_IMAGE_CARRIER,
    split_markdown_block_segments,
    split_markdown_inline_segments,
)
from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.models.semantic_document import SemanticMarkdownSource

# ── Wiki link patterns ───────────────────────────────────────────────────

_IMAGE_PLACEHOLDER_RE = re.compile(r"\{\{IMAGE:([^{}\r\n]+)\}\}")
_IMAGE_SOURCE_FRAGMENT = "#docwen-image-source="


def _image_placeholder_re(image_scope: str | None) -> re.Pattern[str]:
    if image_scope is None:
        return _IMAGE_PLACEHOLDER_RE
    return re.compile(rf"\{{\{{IMAGE@{re.escape(image_scope)}:([^{{}}\r\n]+)\}}\}}")


def _rewrite_non_code_markdown(
    text: str,
    rewrite: Callable[[str, int], str],
    *,
    extended_headings: bool = False,
    structural_tables: bool = False,
) -> str:
    """Apply an inline rewrite only to ordinary Markdown source.

    ``split_markdown_inline_segments`` protects renderer atoms such as code,
    inline HTML and inline math, not code alone. This helper is therefore for
    transforms (for example image-placeholder materialization) that must not
    enter any protected atom.
    """

    offset = 0
    result: list[str] = []
    for block_text, is_literal_block in split_markdown_block_segments(
        text, extended_headings=extended_headings, include_front_matter=False
    ):
        if is_literal_block:
            result.append(block_text)
            offset += len(block_text)
            continue
        for inline_text, is_protected_atom in split_markdown_inline_segments(
            block_text, extended_headings=extended_headings, structural_tables=structural_tables
        ):
            result.append(inline_text if is_protected_atom else rewrite(inline_text, offset))
            offset += len(inline_text)
    return "".join(result)


def materialize_image_placeholders(
    md_body: str,
    *,
    projection: MarkdownProjection | None = None,
    image_scope: str | None = None,
    image_sources: Mapping[str, tuple[str, str]] | None = None,
    extended_headings: bool = False,
    structural_tables: bool = False,
) -> str:
    """Turn core image placeholders into table-safe Markdown images.

    ``process_markdown_links`` emits ``{{IMAGE:path|width|height}}`` for an
    embedded image. Passing that representation directly to Mistune would
    leave a literal placeholder in paragraphs and, more importantly, split a
    table cell at each dimension pipe. This adapter uses an angle-bracketed
    Markdown destination and carries optional dimensions in the title, which
    contains no table delimiters. Literal renderer atoms remain untouched.
    """

    marker = "{{IMAGE:" if image_scope is None else f"{{{{IMAGE@{image_scope}:"
    source_marker = f"{{{{DOCWENIMAGE@{image_scope}:"
    if marker not in md_body and (not image_sources or source_marker not in md_body):
        return md_body

    placeholder_re = _image_placeholder_re(image_scope)
    source_re = re.compile(re.escape(source_marker) + r"[0-9]+\}\}") if image_sources else None
    result = _rewrite_non_code_markdown(
        md_body,
        lambda text, offset: _replace_image_placeholders(
            text,
            placeholder_re,
            decode_path=image_scope is not None,
            source_re=source_re,
            offset=offset,
            projection=projection,
            image_sources=image_sources,
        ),
        extended_headings=extended_headings,
        structural_tables=structural_tables,
    )

    return projection.finish(result) if projection else result


def _replace_image_placeholders(
    text: str,
    placeholder_re: re.Pattern[str],
    *,
    decode_path: bool = False,
    source_re: re.Pattern[str] | None = None,
    offset: int = 0,
    projection: MarkdownProjection | None = None,
    image_sources: Mapping[str, tuple[str, str]] | None = None,
) -> str:
    def replace(match: re.Match[str], source_token: str = "") -> str:
        image_path, width, height, authored_alt = _parse_image_placeholder_payload(
            match.group(1),
            decode_path=decode_path,
        )
        if not image_path:
            return match.group(0)

        normalized_path = image_path.replace("\\", "/")
        markdown_path = quote(normalized_path, safe="/:._-~") if decode_path else normalized_path
        alt_text = (
            authored_alt
            if authored_alt is not None
            else Path(normalized_path).name.replace("[", r"\[").replace("]", r"\]")
        )
        title = ""
        if width is not None or height is not None:
            title = f' "docwen-size={width or ""}x{height or ""}"'
        if source_token:
            # A synthetic title would add whitespace and prevent subscript or superscript parsing.
            markdown_path += _IMAGE_SOURCE_FRAGMENT + quote(source_token, safe="")
        return f"![{alt_text}](<{markdown_path}>{title})"

    def replace_source(match: re.Match[str]) -> str:
        token = match.group()
        source = image_sources.get(token) if image_sources is not None else None
        if source is None:
            return token
        if source[0] == RESOURCELESS_IMAGE_CARRIER:
            return f"![image omitted](<{_IMAGE_SOURCE_FRAGMENT}{quote(token, safe='')}>)"
        placeholder = placeholder_re.fullmatch(source[1])
        return token if placeholder is None else replace(placeholder, token)

    def emit(match: re.Match[str]) -> str:
        result = replace_source(match) if source_re and source_re.fullmatch(match.group()) else replace(match)
        if projection:
            projection.edit(offset + match.start(), offset + match.end(), result)
        return result

    pattern = re.compile(placeholder_re.pattern + "|" + source_re.pattern) if source_re else placeholder_re
    return pattern.sub(emit, text)


def restore_authored_image_nodes(
    nodes: list[dict[str, Any]],
    image_sources: Mapping[str, tuple[str, str]],
    *,
    origins: Mapping[str, SemanticMarkdownSource] | None = None,
) -> None:
    """Keep renderer image attributes separate from the authored spelling used by keep mode."""
    if not image_sources:
        return
    for node in nodes:
        if node.get("type") == "image":
            attrs = node.get("attrs", {})
            path, separator, source_token = (attrs.get("url") or "").rpartition(_IMAGE_SOURCE_FRAGMENT)
            source = image_sources.get(unquote(source_token)) if separator else None
            if source is not None:
                node["_docwen_authored_inline"] = source[0]
                if origins and unquote(source_token) in origins:
                    node["_markdown_source"] = origins[unquote(source_token)]
                attrs["url"] = path
        restore_authored_image_nodes(node.get("children", []), image_sources, origins=origins)


def _parse_image_placeholder_payload(
    payload: str,
    *,
    decode_path: bool = False,
) -> tuple[str, int | None, int | None, str | None]:
    alt_text = None
    if decode_path:
        # Scoped paths and alt labels are percent-encoded, so raw pipes only
        # belong to fields. Table escaping must be removed before decoding.
        payload = payload.replace(r"\|", "|")
        metadata = payload.rsplit("|", 1)
        if len(metadata) == 2 and metadata[1].startswith("alt="):
            payload = metadata[0]
            alt_text = unquote(metadata[1][4:])
    parts = payload.rsplit("|", 2)
    if len(parts) != 3:
        image_path = payload
        if decode_path:
            image_path = unquote(image_path)
        return image_path, None, None, alt_text
    image_path, width_text, height_text = parts
    if (width_text and not width_text.isdigit()) or (height_text and not height_text.isdigit()):
        image_path = payload
        if decode_path:
            image_path = unquote(image_path)
        return image_path, None, None, alt_text
    if decode_path:
        image_path = unquote(image_path)
    width = int(width_text) if width_text else None
    height = int(height_text) if height_text else None
    return image_path, width, height, alt_text
