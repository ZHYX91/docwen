"""Target-aware processing for non-embed Markdown and wiki links."""

from __future__ import annotations

import logging
import re
import secrets
from collections.abc import Callable, Iterator, Sequence
from copy import copy
from dataclasses import replace
from itertools import pairwise
from pathlib import Path, PureWindowsPath
from urllib.parse import quote, unquote, urlsplit

from docwen_core.links._block_context import (
    MarkdownBlockContext,
    closes_code_fence,
    code_fence_marker,
    html_block_mode,
    markdown_source_lines,
)
from docwen_core.links._embed_dispatch import _is_table_context
from docwen_core.links._error_semantics import LinkErrorKind, dispatch_error_output
from docwen_core.links._markdown_inline import (
    _ACTIVE_PROTECTED_TOKENS,
    _ACTIVE_REFERENCE_LABELS,
    _ANGLE_AUTOLINK_RE,
    _INLINE_HTML_RE,
    MarkdownInlineLink,
    MarkdownInlineSourceOwner,
    _contains_active_protected_token,
    _is_backslash_escaped,
    _is_markdown_blank_line,
    _normalize_reference_label,
    encode_markdown_angle_destination,
    encode_markdown_destination_escapes,
    escape_markdown_label,
    escape_markdown_source_literal,
    escape_unescaped_pipes,
    matching_backtick_run_end,
    parse_inline_link,
    parse_markdown_destination,
)
from docwen_core.links._markdown_references import (
    _ACTIVE_REFERENCE_DEFINITIONS,
    _ACTIVE_REFERENCE_IMAGE_SOURCE,
    FootnoteDefinitionContext,
    MarkdownReferenceDefinition,
    parse_markdown_image,
    parse_reference_definition,
    parse_resource_label_reference,
    reference_image_source,
)
from docwen_core.links._patterns import RESOURCELESS_IMAGE_CARRIER
from docwen_core.links._resolver import resolve_file_path
from docwen_core.links._wiki import match_wiki_embed, match_wiki_link
from docwen_core.markdown_math import DISPLAY_MATH_START, display_math_closer, match_formula
from docwen_core.markdown_projection import MarkdownProjection, Run
from docwen_core.models.semantic_document import SemanticMarkdownSource
from docwen_core.yaml_tools import yaml_front_matter_end

logger = logging.getLogger(__name__)


def _unescape_pipe(text: str) -> str:
    """Unescape a pipe in a wiki-link target or display value."""
    return text.replace("\\|", "|")


def _trim_bare_url_candidate(candidate: str) -> tuple[str, str]:
    """Separate a conservative bare URL from trailing prose punctuation."""
    trailing = ""
    while candidate and candidate[-1] in ".,;:!?":
        trailing = candidate[-1] + trailing
        candidate = candidate[:-1]
    while candidate.endswith(")") and candidate.count(")") > candidate.count("("):
        trailing = ")" + trailing
        candidate = candidate[:-1]
    while candidate.endswith("]") and candidate.count("]") > candidate.count("["):
        trailing = "]" + trailing
        candidate = candidate[:-1]
    while candidate.endswith("}") and candidate.count("}") > candidate.count("{"):
        trailing = "}" + trailing
        candidate = candidate[:-1]
    return candidate, trailing


def _bare_url_end(text: str, start: int) -> int | None:
    """Return the visible URL end for the opt-in bare-URL grammar."""
    if not (text.startswith("https://", start) or text.startswith("http://", start)):
        return None
    if start > 0 and (text[start - 1].isalnum() or text[start - 1] in "_/"):
        return None
    end = start
    while end < len(text) and not text[end].isspace() and text[end] not in "<>":
        end += 1
    url, trailing = _trim_bare_url_candidate(text[start:end])
    if not url:
        return None
    try:
        hostname = urlsplit(url).hostname or ""
    except ValueError:
        return None
    if not hostname or not any(char.isalnum() for char in hostname):
        return None
    return end - len(trailing)


def _protected_inline_atom_end(
    text: str,
    start: int,
    *,
    protect_bare_urls: bool,
) -> int | None:
    """Return the end of a renderer atom that link policy must not enter."""
    if text[start] == "<" and not _is_backslash_escaped(text, start):
        match = _ANGLE_AUTOLINK_RE.match(text, start)
        if match is None:
            match = _INLINE_HTML_RE.match(text, start)
        if match is not None:
            return match.end()
    if text[start] == "$" and not _is_backslash_escaped(text, start):
        formula = match_formula(text, start)
        if formula is not None:
            return formula["end"]
    if protect_bare_urls and text[start] == "h":
        return _bare_url_end(text, start)
    return None


def _matching_math_block_end(
    lines: Sequence[str],
    start: int,
    context: MarkdownBlockContext,
    containers: tuple[object, ...],
) -> tuple[int | None, int]:
    """Prove one complete math block in the current logical container scope.

    A snapshot uses the same qualified container exits as the main block scan.
    Context rows replace their state collections, so this shallow copy cannot
    mutate the caller's lifecycle.
    """
    candidate_context = copy(context)
    candidate_context.end_paragraph()
    for index in range(start + 1, len(lines)):
        row = candidate_context.line(lines[index], allow_new=False, allow_lazy=True, literal=True)
        if row.containers[: len(containers)] != containers:
            return None, index
        if display_math_closer(row.content) is not None:
            return (index, index) if display_math_closer(row.content, standalone=True) is not None else (None, index)
    return None, len(lines)


def _matching_reference_definition(
    lines: Sequence[str],
    start: int,
    first: str,
    context: MarkdownBlockContext,
    containers: tuple[object, ...],
    line_offset: int,
) -> tuple[MarkdownReferenceDefinition, int] | None:
    """Read only the continuation needed by a definition in this container."""
    if re.match(r" {0,3}\[", first) is None:
        return None
    candidate_context = copy(context)
    candidate_context.end_paragraph()
    parts = [first]
    definition, continuation = parse_reference_definition(first)
    for index in range(start + 1, len(lines)):
        if continuation is None:
            break
        row = candidate_context.line(lines[index], allow_new=False, allow_lazy=False, literal=True)
        if row.containers != containers or _is_markdown_blank_line(row.content.rstrip("\r\n")):
            break
        parts.append(row.content)
        if continuation and not any(
            char == continuation and not _is_backslash_escaped(row.content, offset)
            for offset, char in enumerate(row.content)
        ):
            # A long multiline title is scanned once, not reparsed for every
            # continuation line. Only its first possible closer needs a parse.
            continue
        definition, continuation = parse_reference_definition("".join(parts))
    if definition is None:
        return None
    candidate = "".join(parts)
    # Map the logical definition back through the quote/list prefixes removed
    # above. The first physical line includes any indentation and container.
    end_index = start + len(markdown_source_lines(candidate[: definition.end])) - 1
    target_start = line_offset + definition.target_start
    remaining = definition.target_start
    for index, part in enumerate(parts, start):
        target_start += len(lines[index]) - len(part)
        if remaining < len(part):
            break
        remaining -= len(part)
    end = line_offset + sum(map(len, lines[start : end_index + 1]))
    # The destination and title may continue too. Only label rows carry
    # evidence, using the very same prefix removal that produced the label.
    label_lines = len(re.findall(r"\r\n?|\n", definition.label))
    prefixes = tuple(len(lines[start + i]) - len(parts[i]) for i in range(1, label_lines + 1))
    return replace(
        definition, start=line_offset, end=end, target_start=target_start, label_prefixes=prefixes
    ), end_index


def _split_fenced_code_blocks(
    md: str,
    *,
    extended_headings: bool = False,
    references: dict[str, MarkdownReferenceDefinition] | None = None,
    source_prefixes: dict[int, int] | None = None,
    note_indents: dict[int, int] | None = None,
    source_base: int = 0,
    front_matter_end: int,
) -> list[tuple[str, bool]]:
    """Split Markdown into ``(segment, is_fenced_code)`` pairs."""
    segments: list[tuple[str, bool]] = []
    if not md:
        return segments

    if not front_matter_end and md.startswith("\ufeff"):
        front_matter_end = 1
    if front_matter_end:
        segments.append((md[:front_matter_end], True))
    lines = markdown_source_lines(md[front_matter_end:])
    context = MarkdownBlockContext(extended_headings=extended_headings)
    footnotes = FootnoteDefinitionContext()
    buffer: list[str] = []
    in_fence = False
    in_math_block = False
    math_end_index: int | None = None
    math_no_closer_until: dict[tuple[object, ...], int] = {}
    html_end_marker: str | None = None
    html_until_blank = False
    fence = ""
    literal_containers: tuple[object, ...] = ()
    reference_end_index = -1
    source_offset = front_matter_end

    for line_index, line in enumerate(lines):
        line_offset = source_offset
        source_offset += len(line)
        in_literal = (
            in_fence
            or in_math_block
            or html_end_marker is not None
            or html_until_blank
            or line_index <= reference_end_index
        )
        indent = note_indents.get(source_base + line_offset, 0) if note_indents else 0
        source_line = context.line(line, allow_new=not in_literal, allow_lazy=True, literal=in_literal, offset=indent)
        if in_literal and source_line.containers[: len(literal_containers)] != literal_containers:
            segments.append(("".join(buffer), True))
            buffer = []
            in_fence = in_math_block = html_until_blank = False
            math_end_index = None
            html_end_marker = None
            fence = ""
            source_line = context.line(line, allow_lazy=True, offset=indent)
        block_line = source_line.content
        if source_prefixes is not None:
            source_prefixes[line_offset] = source_line.content_start
        if line_index <= reference_end_index:
            buffer.append(line)
            context.end_paragraph()
            if line_index == reference_end_index:
                segments.append(("".join(buffer), True))
                buffer = []
            continue
        if html_end_marker is not None or html_until_blank:
            if html_until_blank and _is_markdown_blank_line(block_line.rstrip("\r\n")):
                segments.append(("".join(buffer), True))
                buffer = []
                html_until_blank = False
            else:
                buffer.append(line)
                if html_end_marker is not None and html_end_marker in line.lower():
                    segments.append(("".join(buffer), True))
                    buffer = []
                    html_end_marker = None
                continue
        if in_math_block:
            buffer.append(line)
            if line_index == math_end_index:
                segments.append(("".join(buffer), True))
                buffer = []
                in_math_block = False
                math_end_index = None
            continue
        if not in_fence:
            footnote_line = bool(indent) or footnotes.consumes(block_line, source_line.containers)
            if footnote_line:
                context.end_paragraph()
            if not footnote_line and not source_line.paragraph_continuation and source_line.block_kind == "paragraph":
                reference = _matching_reference_definition(
                    lines, line_index, block_line, context, source_line.containers, line_offset
                )
                if reference is not None:
                    definition, reference_end_index = reference
                    if references is not None:
                        references.setdefault(_normalize_reference_label(definition.label), definition)
                    if buffer:
                        segments.append(("".join(buffer), False))
                        buffer = []
                    context.end_paragraph()
                    literal_containers = source_line.containers
                    if reference_end_index == line_index:
                        segments.append((line, True))
                    else:
                        buffer.append(line)
                    continue
            html_mode = html_block_mode(
                block_line,
                allow_type7=not source_line.paragraph_continuation,
            )
            if html_mode is not None:
                if buffer:
                    segments.append(("".join(buffer), False))
                    buffer = []
                html_end_marker, html_until_blank = html_mode
                literal_containers = source_line.containers
                buffer.append(line)
                if html_end_marker is not None and html_end_marker in line.lower():
                    segments.append(("".join(buffer), True))
                    buffer = []
                    html_end_marker = None
                continue
            logical_line = block_line.rstrip("\r\n")
            math_opening = DISPLAY_MATH_START.match(logical_line)
            single_line_math = (
                match_formula(logical_line, math_opening.end() - 2, standalone=True) if math_opening else None
            )
            if single_line_math is not None:
                context.end_paragraph()
                if buffer:
                    segments.append(("".join(buffer), False))
                    buffer = []
                segments.append((line, True))
                continue
            if (
                math_opening is not None
                and display_math_closer(logical_line, math_opening.end()) is None
                and math_no_closer_until.get(source_line.containers, -1) <= line_index
            ):
                closing_index, checked_until = _matching_math_block_end(
                    lines, line_index, context, source_line.containers
                )
                if closing_index is None:
                    # Several unclosed openers in one owner must not rescan its
                    # whole suffix. A new container identity has its own scope.
                    math_no_closer_until[source_line.containers] = checked_until
                else:
                    if buffer:
                        segments.append(("".join(buffer), False))
                        buffer = []
                    in_math_block = True
                    math_end_index = closing_index
                    context.end_paragraph()
                    literal_containers = source_line.containers
                    buffer.append(line)
                    continue
            marker = code_fence_marker(block_line)
            if marker:
                if buffer:
                    segments.append(("".join(buffer), False))
                    buffer = []
                in_fence = True
                fence = marker
                literal_containers = source_line.containers
                buffer.append(line)
                continue
            if source_line.block_kind == "indented_code":
                if buffer:
                    segments.append(("".join(buffer), False))
                    buffer = []
                segments.append((line, True))
                continue
            buffer.append(line)
            continue

        buffer.append(line)
        if closes_code_fence(block_line, fence):
            segments.append(("".join(buffer), True))
            buffer = []
            in_fence = False
            fence = ""

    if buffer:
        segments.append(
            (
                "".join(buffer),
                in_fence or in_math_block or html_end_marker is not None or html_until_blank,
            )
        )
    return segments


def split_markdown_block_segments(
    md: str, *, extended_headings: bool = False, include_front_matter: bool = True
) -> list[tuple[str, bool]]:
    """Split Markdown into visible and renderer-protected block segments."""

    return _split_fenced_code_blocks(
        md,
        extended_headings=extended_headings,
        front_matter_end=yaml_front_matter_end(md) if include_front_matter else 0,
    )


def _inline_source_owners(
    segment: str,
    *,
    protect_bare_urls: bool = True,
    protect_link_label_atoms: bool = False,
    include_link_metadata: bool = False,
    include_link_syntax: bool = False,
    constructs: dict[int, MarkdownInlineLink] | None = None,
    offset: int = 0,
    remaining_depth: int | None = None,
) -> list[MarkdownInlineSourceOwner]:
    """Collect exact source ranges with the same grammar used by link policy."""
    owners: list[MarkdownInlineSourceOwner] = []

    index = 0
    while index < len(segment):
        if not protect_bare_urls and segment[index] == "h":
            bare_url_end = _bare_url_end(segment, index)
            if bare_url_end is not None:
                index = bare_url_end
                continue
        construct = parse_markdown_image(segment, index)
        if construct is None:
            construct = parse_inline_link(segment, index, image=False)
        if construct is None and include_link_syntax:
            construct = parse_resource_label_reference(segment, index)
        if construct is not None:
            if remaining_depth == 0:
                from docwen_core.markdown_analysis import MarkdownAnalysisError

                raise MarkdownAnalysisError("markdown_container_depth_exceeded")
            if constructs is not None:
                constructs[offset + index] = replace(construct, end=offset + construct.end)
            if include_link_syntax:
                owners.append(
                    MarkdownInlineSourceOwner(index, index + (2 if construct.is_image else 1), "link_metadata")
                )
            if protect_link_label_atoms:
                label_start = index + (2 if construct.is_image else 1)
                projection = _ACTIVE_REFERENCE_IMAGE_SOURCE.get()
                token = None
                if projection is not None and projection.source == segment:
                    token = _ACTIVE_REFERENCE_IMAGE_SOURCE.set(
                        projection.region(label_start, label_start + len(construct.label))
                    )
                try:
                    label_owners = _inline_source_owners(
                        construct.label,
                        protect_bare_urls=protect_bare_urls,
                        protect_link_label_atoms=True,
                        include_link_metadata=include_link_metadata,
                        include_link_syntax=include_link_syntax,
                        constructs=constructs,
                        offset=offset + label_start,
                        remaining_depth=remaining_depth - 1 if remaining_depth is not None else None,
                    )
                finally:
                    if token is not None:
                        _ACTIVE_REFERENCE_IMAGE_SOURCE.reset(token)
                for owner in label_owners:
                    owners.append(
                        MarkdownInlineSourceOwner(label_start + owner.start, label_start + owner.end, owner.kind)
                    )
            if include_link_metadata:
                label_close = index + (2 if construct.is_image else 1) + len(construct.label)
                owners.append(MarkdownInlineSourceOwner(label_close, construct.end, "link_metadata"))
            index = construct.end
            continue
        wiki_match = match_wiki_embed(segment, index)
        if wiki_match is None:
            wiki_match = match_wiki_link(segment, index)
        if wiki_match is not None:
            if include_link_metadata:
                owners.append(MarkdownInlineSourceOwner(index, wiki_match.end(), "wikilink"))
            index = wiki_match.end()
            continue
        atom_end = _protected_inline_atom_end(
            segment,
            index,
            protect_bare_urls=protect_bare_urls,
        )
        if atom_end is not None:
            owners.append(MarkdownInlineSourceOwner(index, atom_end, "url" if segment[index] == "h" else "literal"))
            index = atom_end
            continue
        if segment[index] != "`":
            index += 1
            continue
        if _is_backslash_escaped(segment, index):
            index += 1
            continue

        code_end = matching_backtick_run_end(segment, index)
        if code_end is None:
            run_length = 1
            while index + run_length < len(segment) and segment[index + run_length] == "`":
                run_length += 1
            index += run_length
            continue

        fence_length = 1
        while index + fence_length < len(segment) and segment[index + fence_length] == "`":
            fence_length += 1
        if code_end <= index + fence_length:
            index += fence_length
            continue

        owners.append(MarkdownInlineSourceOwner(index, code_end, "literal"))
        index = code_end

    return owners


def markdown_inline_source_owners(
    segment: str,
    *,
    include_link_syntax: bool = False,
    constructs: dict[int, MarkdownInlineLink] | None = None,
    offset: int = 0,
    remaining_depth: int | None = None,
) -> list[MarkdownInlineSourceOwner]:
    """Return renderer literals and parsed link metadata at exact source offsets.

    Callers project authoritative blocks first. Wiki ownership protects its
    internal delimiters without deciding whether its semantic record is hidden.
    This scanner does not decide comment ownership: an earlier comment can
    invalidate later-looking owners, requiring a scan of the remaining suffix.
    """
    return _inline_source_owners(
        segment,
        protect_link_label_atoms=True,
        include_link_metadata=True,
        include_link_syntax=include_link_syntax,
        constructs=constructs,
        offset=offset,
        remaining_depth=remaining_depth,
    )


def _split_inline_code_spans(
    segment: str,
    *,
    protect_bare_urls: bool = True,
    protect_link_label_atoms: bool = False,
) -> list[tuple[str, bool]]:
    """Split non-fenced Markdown into visible text and protected atoms."""
    if not segment:
        return []
    parts: list[tuple[str, bool]] = []
    cursor = 0
    for owner in _inline_source_owners(
        segment, protect_bare_urls=protect_bare_urls, protect_link_label_atoms=protect_link_label_atoms
    ):
        if cursor < owner.start:
            parts.append((segment[cursor : owner.start], False))
        parts.append((segment[owner.start : owner.end], True))
        cursor = owner.end
    if cursor < len(segment):
        parts.append((segment[cursor:], False))
    return parts or [(segment, False)]


def _visible_markdown_images(
    segment: str,
    *,
    cancellation_check: Callable[[], None] | None = None,
    include_resource_less: bool = False,
) -> Iterator[tuple[int, MarkdownInlineLink]]:
    """Visit linked image resources, including image occurrences in link labels."""
    index = label_end = link_end = 0
    label_atoms: dict[int, int] = {}
    while index < len(segment):
        if cancellation_check is not None:
            cancellation_check()
        if index == label_end and index < link_end:
            index = link_end
            continue
        if index in label_atoms:
            index = label_atoms[index]
            continue
        image = parse_markdown_image(segment, index)
        if image is not None and (index >= label_end or image.end <= label_end):
            resource_less = image.end - index == len(RESOURCELESS_IMAGE_CARRIER) and segment.startswith(
                RESOURCELESS_IMAGE_CARRIER, index
            )
            if include_resource_less or not resource_less:
                yield index, image
            index = image.end
            continue
        link = parse_inline_link(segment, index, image=False) if index >= label_end else None
        if link is not None:
            index += 1
            label_end, link_end = index + len(link.label), link.end
            label_atoms = {index + atom.start: index + atom.end for atom in _inline_source_owners(link.label)}
        elif segment[index] in "[!":
            # Unlike a Markdown link label, a Wiki alias never owns a nested image.
            limit = label_end if index < label_end else None
            wiki = match_wiki_link(segment, index, limit) or match_wiki_embed(segment, index, limit)
            index = wiki.end() if wiki is not None else index + 1
        else:
            index += 1


def split_markdown_inline_segments(
    segment: str,
    *,
    protect_bare_urls: bool = True,
    protect_link_label_atoms: bool = False,
    structural_tables: bool = False,
    extended_headings: bool = False,
) -> list[tuple[str, bool]]:
    """Split one block segment into visible and protected inline atoms.

    Source projections may opt into label atoms while link rewriting keeps
    complete link constructs intact. Only renderer literals inside a parsed
    label are protected; ordinary label text remains visible.
    """

    projection = reference_image_source(
        segment, structural_tables=structural_tables, extended_headings=extended_headings
    )
    parts: list[tuple[str, bool]] = []
    for start, end in pairwise(projection.boundaries):
        region = projection.region(start, end)
        token = _ACTIVE_REFERENCE_IMAGE_SOURCE.set(region)
        try:
            parts.extend(
                _split_inline_code_spans(
                    region.source,
                    protect_bare_urls=protect_bare_urls,
                    protect_link_label_atoms=protect_link_label_atoms,
                )
            )
        finally:
            _ACTIVE_REFERENCE_IMAGE_SOURCE.reset(token)
    return parts


def _map_visible_markdown(
    text: str,
    transform: Callable[[str], str],
    *,
    projection: MarkdownProjection | None = None,
    protect_bare_urls: bool = True,
    protect_source_comments: bool = False,
    include_front_matter: bool = True,
    structural_tables: bool = False,
    extended_headings: bool = False,
    cancellation_check: Callable[[], None] | None = None,
) -> str:
    """Apply *transform* once with renderer atoms replaced by scoped tokens."""

    def check_cancelled() -> None:
        if cancellation_check is not None:
            cancellation_check()

    check_cancelled()
    protected: dict[str, str] = {}
    active_tokens: set[str] = set()
    nonce = secrets.token_hex(16)

    captured: dict[str, tuple[str, str, int, tuple[Run, ...]]] = {}

    def mask(value: str, offset: int, *, comment: bool = False, container_prefix: str = "") -> str:
        index = len(protected)
        # Comment tokens are re-scanned by the block lexer. They must not
        # introduce HTML block authority over adjacent authored lines.
        opening, closing = ("\ue000", "\ue001") if comment else ("<", ">")
        token = f"{opening}DOCWEN-VISIBLE-{nonce}-{index}{closing}"
        while token in text or token in protected:
            index += 1
            token = f"{opening}DOCWEN-VISIBLE-{nonce}-{index}{closing}"
        leading_match = re.match(r"[ \t]*", value)
        assert leading_match is not None
        leading = container_prefix or leading_match.group(0)
        line_endings = "".join(re.findall(r"\r\n|\r|\n", value))
        # Retain horizontal indentation so a protected indented-code line can
        # still carry surrounding block context.  In particular, Mistune's
        # footnote grammar owns a 1..4-space continuation even when a following
        # tab makes that physical line look like four-column indented code.
        placeholder = leading + token + line_endings
        if projection:
            captured[token] = (placeholder, value, len(leading), tuple(projection.slice(offset, offset + len(value))))
            projection.edit(offset, offset + len(value), placeholder)
        protected[placeholder] = value
        active_tokens.add(token)
        return placeholder

    front_matter_end = yaml_front_matter_end(text) if include_front_matter else 0
    comment_masked = text
    if protect_source_comments:
        from docwen_core.links._source_ownership import _collect_source_owners

        check_cancelled()
        comment_parts: list[str] = []
        cursor = 0
        for owner in _collect_source_owners(
            text,
            body_start=front_matter_end,
            structural_tables=structural_tables,
            extended_headings=extended_headings,
        ):
            check_cancelled()
            if owner.kind == "comment":
                comment_parts.append(text[cursor : owner.start])
                comment_parts.append(mask(text[owner.start : owner.end], owner.start, comment=True))
                cursor = owner.end
        comment_parts.append(text[cursor:])
        comment_masked = "".join(comment_parts)
        if projection:
            projection.finish(comment_masked)
    check_cancelled()
    reference_definitions: dict[str, MarkdownReferenceDefinition] = {}
    source_prefixes: dict[int, int] = {}
    block_segments = _split_fenced_code_blocks(
        comment_masked,
        extended_headings=extended_headings,
        front_matter_end=front_matter_end,
        references=reference_definitions,
        source_prefixes=source_prefixes,
    )
    if projection:
        for key, definition in reference_definitions.items():
            origin = projection.origin(definition.start, definition.end)
            if isinstance(origin, SemanticMarkdownSource):
                projection.definitions.setdefault(key, (origin.start, origin.end))
    block_parts: list[str] = []
    block_offset = 0
    for segment, is_protected in block_segments:
        prefix_length = source_prefixes.get(block_offset, 0)
        block_parts.append(
            mask(segment, block_offset, container_prefix=segment[:prefix_length]) if is_protected else segment
        )
        block_offset += len(segment)
    block_masked = "".join(block_parts)
    if projection:
        projection.finish(block_masked)
    check_cancelled()
    reference_token = _ACTIVE_REFERENCE_LABELS.set(frozenset(reference_definitions))
    definitions_token = _ACTIVE_REFERENCE_DEFINITIONS.set(reference_definitions)
    try:
        offset = 0
        inline_parts = []
        for segment, is_protected in split_markdown_inline_segments(
            block_masked,
            protect_bare_urls=protect_bare_urls,
            structural_tables=structural_tables,
            extended_headings=extended_headings,
        ):
            inline_parts.append(mask(segment, offset) if is_protected else segment)
            offset += len(segment)
        inline_masked = "".join(inline_parts)
        if projection:
            projection.finish(inline_masked)
        check_cancelled()
        context_token = _ACTIVE_PROTECTED_TOKENS.set(frozenset(active_tokens))
        source_token = _ACTIVE_REFERENCE_IMAGE_SOURCE.set(
            reference_image_source(
                inline_masked, structural_tables=structural_tables, extended_headings=extended_headings
            )
        )
        try:
            result = transform(inline_masked)
        finally:
            _ACTIVE_REFERENCE_IMAGE_SOURCE.reset(source_token)
            _ACTIVE_PROTECTED_TOKENS.reset(context_token)
    finally:
        _ACTIVE_REFERENCE_DEFINITIONS.reset(definitions_token)
        _ACTIVE_REFERENCE_LABELS.reset(reference_token)
    if projection:
        projection.finish(result)
        # Tokens are request-private. Unwrap each of the three nested mask
        # layers in one scan, recovering the exact slices captured on entry.
        if not captured:
            return result
        pattern = re.compile(r"[<\ue000]DOCWEN-VISIBLE-" + nonce + r"-[0-9]+[>\ue001]")
        for _ in range(3):
            cursor = 0
            output = []
            for marker in pattern.finditer(result):
                check_cancelled()
                entry = captured.get(marker.group())
                if entry is None:
                    continue
                placeholder, original, lead, runs = entry
                start = marker.start() - lead
                if start < cursor or not result.startswith(placeholder, start):
                    continue
                output.extend((result[cursor:start], original))
                cursor = start + len(placeholder)
                projection.edit(start, cursor, original, runs=runs)
            if not output:
                break
            output.append(result[cursor:])
            result = projection.finish("".join(output))
        return result
    for placeholder, original in reversed(protected.items()):
        check_cancelled()
        result = result.replace(placeholder, original)
    check_cancelled()
    return result


def _replace_markdown_links(
    segment: str,
    replacer: Callable[[str, str, str], str | None],
    *,
    projection: MarkdownProjection | None = None,
    resource_references: bool = False,
    image_prefix: str | None = None,
    table_safe: bool = False,
    cancellation_check: Callable[[], None] | None = None,
) -> str:
    """Replace standard Markdown links while supporting nested URL parens."""
    if not segment:
        return segment

    parts: list[str] = []
    cursor = 0
    index = 0
    while index < len(segment):
        if cancellation_check is not None:
            cancellation_check()
        image_construct = parse_markdown_image(segment, index)
        if image_construct is not None:
            index = image_construct.end
            continue
        if segment[index] != "[":
            embed = match_wiki_embed(segment, index) if segment[index] == "!" else None
            index = embed.end() if embed is not None else index + 1
            continue

        construct = parse_inline_link(segment, index, image=False)
        if construct is None and resource_references:
            construct = parse_resource_label_reference(segment, index, image_prefix=image_prefix)
        if construct is None:
            # Keep the original label intact for the subsequent Wiki policy pass.
            navigation = match_wiki_link(segment, index)
            index = navigation.end() if navigation is not None else index + 1
            continue
        original = segment[index : construct.end]
        if projection:
            projection.current_link = projection.origin(index, construct.end, construct.reference_label)
        replacement = replacer(construct.label, construct.target, original)
        in_table = table_safe and _is_table_context(segment, index)
        if replacement is None and in_table:
            replacement = original
        if replacement is not None:
            if in_table:
                replacement = escape_unescaped_pipes(replacement)
            parts.append(segment[cursor:index])
            parts.append(replacement)
            if projection:
                projection.project_link(index, construct.end, replacement, index + 1, construct.label)
            cursor = construct.end
        index = construct.end

    parts.append(segment[cursor:])
    return "".join(parts)


def _canonical_local_docx_target(
    raw_target: str,
    source_file_path: str,
) -> str | None:
    """Return an absolute file-URI Markdown target for a local destination."""
    parsed_target = parse_markdown_destination(raw_target)
    if parsed_target is None or not parsed_target.destination:
        return None
    destination = encode_markdown_destination_escapes(parsed_target.destination)
    suffix = parsed_target.suffix
    if not destination or destination.startswith("#"):
        return None

    if re.match(r"^[A-Za-z]:[/\\]", destination):
        path_and_query, separator, fragment = destination.partition("#")
        path_text, query_separator, query = path_and_query.partition("?")
        target = PureWindowsPath(unquote(path_text)).as_uri()
        if query_separator:
            target += f"?{query}"
        if separator:
            target += f"#{quote(unquote(fragment), safe='/-._~')}"
        return f"<{target}>{suffix}"

    parsed = urlsplit(destination)
    if parsed.scheme or parsed.netloc or not parsed.path:
        return None

    local_path = Path(unquote(parsed.path))
    if not local_path.is_absolute():
        if not source_file_path:
            return None
        local_path = Path(source_file_path).parent / local_path
    target = local_path.resolve().as_uri()
    if parsed.query:
        target += f"?{parsed.query}"
    if parsed.fragment:
        target += f"#{quote(unquote(parsed.fragment), safe='/-._~')}"
    return f"<{target}>{suffix}"


def project_field_links(
    text: str,
    *,
    source_file_path: str,
    wiki_mode: str,
    markdown_mode: str,
    search_dirs: Sequence[str],
    on_not_found: str,
    hyperlink_renderer: Callable[[str, str], str],
    local_lookup_allowed: bool = True,
    wiki_hyperlink_fallback: str = "extract_text",
    markdown_hyperlink_fallback: str = "extract_text",
    hyperlink_projection: Callable[[str, str, str, str], str] | None = None,
    literal_projection: Callable[[str], str] | None = None,
    markdown_text_renderer: Callable[[str], str] | None = None,
    target_format: str = "docx",
) -> str:
    """Project ordinary links into a field consumer without reparsing kept text."""
    return _process_non_embed_links(
        text,
        source_file_path=source_file_path,
        wiki_mode=wiki_mode,
        markdown_mode=markdown_mode,
        search_dirs=search_dirs,
        on_not_found=on_not_found,
        target_format=target_format,
        literal_projection=literal_projection,
        markdown_text_renderer=markdown_text_renderer,
        canonicalize_local_docx_targets=True,
        literal_keep=True,
        hyperlink_projection=hyperlink_projection,
        hyperlink_renderer=hyperlink_renderer,
        local_lookup_allowed=local_lookup_allowed,
        wiki_hyperlink_fallback=wiki_hyperlink_fallback,
        markdown_hyperlink_fallback=markdown_hyperlink_fallback,
    )


def safe_hyperlink_target(target: str, *, internal: bool, local_lookup_allowed: bool = True) -> bool:
    target = encode_markdown_destination_escapes(target)
    if not target or any(ord(char) < 32 for char in target):
        return False
    if target.startswith("#"):
        return internal
    if target.startswith("//"):
        return False
    if re.match(r"^[A-Za-z]:[/\\]", target):
        return True
    try:
        parsed_uri = urlsplit(target)
        scheme = parsed_uri.scheme.lower()
    except ValueError:
        return False
    if scheme in ("http", "https", "ftp", "obsidian"):
        return bool(parsed_uri.netloc)
    if scheme in ("mailto", "file"):
        return bool(parsed_uri.path)
    return not scheme and (local_lookup_allowed or not parsed_uri.path)


def markdown_label_mode(address: str, mode: str, fallback: str, *, internal: bool, local_lookup_allowed: bool) -> str:
    """Only extracted labels re-enter Wiki processing outside the outer hyperlink."""
    if mode == "hyperlink" and not safe_hyperlink_target(
        address, internal=internal, local_lookup_allowed=local_lookup_allowed
    ):
        return fallback
    return mode


def _process_non_embed_links(
    text: str,
    *,
    source_file_path: str,
    wiki_mode: str = "keep",
    markdown_mode: str = "keep",
    search_dirs: Sequence[str] | None = None,
    target_format: str | None = None,
    on_not_found: str = "placeholder",
    canonicalize_local_docx_targets: bool = False,
    table_safe: bool = False,
    literal_keep: bool = False,
    literal_projection: Callable[[str], str] | None = None,
    markdown_text_renderer: Callable[[str], str] | None = None,
    local_lookup_allowed: bool = True,
    wiki_hyperlink_fallback: str = "extract_text",
    markdown_hyperlink_fallback: str = "extract_text",
    hyperlink_renderer: Callable[[str, str], str] | None = None,
    hyperlink_projection: Callable[[str, str, str, str], str] | None = None,
    projection: MarkdownProjection | None = None,
    authored_markdown_link: Callable[[str], str] | None = None,
    declared_wiki_link: Callable[[str, str], str | None] | None = None,
    resource_references: bool = False,
    image_prefix: str | None = None,
    protect_source_comments: bool = False,
    structural_tables: bool = False,
    extended_headings: bool = False,
    cancellation_check: Callable[[], None] | None = None,
) -> str:
    """Process links outside fenced and inline code.

    ``hyperlink`` becomes renderer-ready Markdown for DOCX, or passes through
    an explicit request-owned projection for another native consumer. Without
    a native sink, the independent fallback policy applies. DOCX ``keep``
    escapes source syntax so the renderer emits it literally.
    """
    if not text:
        return text

    normalized_target = (target_format or "").strip().lower()

    def literal(value: str) -> str:
        return escape_markdown_source_literal(value) if normalized_target == "docx" and not literal_keep else value

    def fallback(original: str, display: str, target: str, mode: str) -> str:
        if mode == "extract_address":
            return literal(target)
        if mode == "extract_text":
            return display
        return literal(original)

    def safe_target(target: str) -> bool:
        return safe_hyperlink_target(target, internal=hyperlink_projection is not None and normalized_target == "docx")

    issued_links: set[str] = set()

    def emit_link(label: str, target: str, original: str, syntax: str) -> str:
        parsed = parse_markdown_destination(target)
        if hyperlink_projection is not None and parsed is not None:
            result = hyperlink_projection(label, parsed.destination, original, syntax)
            issued_links.add(result)
            return result
        if hyperlink_renderer is not None and parsed is not None:
            return hyperlink_renderer(label, parsed.destination)
        return f"[{label}]({target})"

    def _replace_wiki(match: re.Match[str]) -> str:
        target = _unescape_pipe((match.group(1) or "").strip())
        display_raw = match.group(2)
        display = _unescape_pipe(display_raw.strip()) if display_raw else target
        # Wiki display text is metadata, including comment and note-looking
        # punctuation. Its generated Markdown spelling must remain literal
        # when downstream DOCX consumers inspect the processed source.
        display_source = (
            escape_markdown_source_literal(display) if normalized_target == "docx" and not literal_keep else display
        )
        # A field's extracted text is already plain text, whereas its hyperlink
        # callback consumes a Markdown label before materializing a Word run.
        display_label = (
            escape_markdown_source_literal(display)
            if normalized_target == "docx" or hyperlink_projection is not None
            else escape_markdown_label(display)
        )

        if wiki_mode == "keep" and normalized_target == "docx" and not literal_keep:
            return escape_markdown_source_literal(match.group(0))
        if wiki_mode == "extract_address":
            return literal(target)
        if wiki_mode == "extract_text":
            return display_source
        if wiki_mode == "remove":
            return ""

        if wiki_mode == "hyperlink" and (
            (normalized_target in ("xlsx", "csv") and hyperlink_projection is None) or not safe_target(target)
        ):
            return fallback(match.group(0), display_source, target, wiki_hyperlink_fallback)
        should_resolve = wiki_mode == "resolve" or (
            wiki_mode == "hyperlink" and (normalized_target == "docx" or hyperlink_projection is not None)
        )
        if not should_resolve:
            return match.group(0)
        if not target:
            return display_source

        if declared_wiki_link is not None:
            declared_target = declared_wiki_link(match.group(0), target)
            if declared_target is not None:
                destination = encode_markdown_angle_destination(declared_target)
                return emit_link(display_label, f"<{destination}>", match.group(0), "wiki")

        encoded_target = encode_markdown_destination_escapes(target)
        path_and_query, separator, raw_fragment = encoded_target.partition("#")
        raw_path, query_separator, raw_query = path_and_query.partition("?")
        target_path = unquote(raw_path)
        fragment = unquote(raw_fragment)
        if not raw_path and hyperlink_projection is not None:
            return emit_link(display_label, f"<{encode_markdown_angle_destination(target)}>", match.group(0), "wiki")
        if not raw_path:
            # Word output has no heading-bookmark contract yet.  Rendering a
            # fragment-only target as a hyperlink would therefore create only
            # underlined text with no navigation semantics.  Match both
            # reference implementations and degrade honestly to display text.
            return display_source

        if re.match(r"^(?:https?|ftp|file|mailto):", raw_path, re.IGNORECASE):
            destination = encode_markdown_angle_destination(target)
            return emit_link(display_label, f"<{destination}>", match.group(0), "wiki")
        if encoded_target.startswith("//"):
            return display_source

        if not local_lookup_allowed:
            return fallback(match.group(0), display_source, target, wiki_hyperlink_fallback)
        resolved = resolve_file_path(
            raw_path,
            source_file_path,
            search_dirs=list(search_dirs) if search_dirs is not None else None,
        )
        if resolved is None:
            if wiki_mode == "hyperlink":
                return fallback(match.group(0), display_source, target, wiki_hyperlink_fallback)
            heading = fragment if separator and not fragment.startswith("^") else None
            block_id = fragment[1:] if separator and fragment.startswith("^") else None
            error_output = dispatch_error_output(
                LinkErrorKind.FILE_NOT_FOUND,
                on_not_found,
                target_path,
                heading=heading,
                block_id=block_id,
                original_link=match.group(0),
            )
            if normalized_target == "docx" and not literal_keep:
                return escape_markdown_source_literal(error_output)
            return error_output
        if canonicalize_local_docx_targets and (normalized_target == "docx" or hyperlink_projection is not None):
            path_text = Path(resolved).resolve().as_uri()
            if query_separator:
                path_text = f"{path_text}?{raw_query}"
            if separator:
                path_text = f"{path_text}#{quote(unquote(fragment), safe='/-._~')}"
            return emit_link(display_label, f"<{path_text}>", match.group(0), "wiki")

        try:
            source_dir = Path(source_file_path).parent
            path_text = Path(resolved).relative_to(source_dir).as_posix()
        except ValueError:
            path_text = resolved.replace("\\", "/")
        path_text = quote(path_text, safe="/:._-~")
        if query_separator:
            path_text = f"{path_text}?{raw_query}"
        if separator:
            path_text = f"{path_text}#{quote(fragment, safe='/-._~')}"
        return emit_link(display_label, f"<{path_text}>", match.group(0), "wiki")

    def _replace_markdown(display: str, target: str, original: str) -> str | None:
        display_text = display.strip()
        needs_plain = markdown_mode == "extract_text" or (
            markdown_mode == "hyperlink" and markdown_hyperlink_fallback == "extract_text"
        )
        display_plain = (
            markdown_text_renderer(display_text) if markdown_text_renderer is not None and needs_plain else display_text
        )
        target_text = target.strip(" \t\r\n")
        parsed_target = parse_markdown_destination(target_text)
        address = parsed_target.destination if parsed_target is not None else target_text
        if markdown_mode == "extract_address":
            return literal(address)
        if markdown_mode == "hyperlink" and (
            (normalized_target in ("xlsx", "csv") and hyperlink_projection is None)
            or markdown_label_mode(
                address,
                markdown_mode,
                markdown_hyperlink_fallback,
                internal=hyperlink_projection is not None and normalized_target == "docx",
                local_lookup_allowed=local_lookup_allowed,
            )
            != "hyperlink"
        ):
            return fallback(original, display_plain or literal(address), address, markdown_hyperlink_fallback)
        if markdown_mode == "extract_text":
            if not display_text and normalized_target == "docx" and not literal_keep:
                return escape_markdown_source_literal(target_text)
            return display_plain or target_text or ""
        if markdown_mode == "remove":
            return ""
        if markdown_mode == "keep" and normalized_target == "docx" and not literal_keep:
            return escape_markdown_source_literal(original)
        if markdown_mode == "hyperlink" and (normalized_target == "docx" or hyperlink_projection is not None):
            parsed_target = parse_markdown_destination(target_text)
            if parsed_target is None:
                return None
            if parsed_target.destination.startswith("#") and hyperlink_projection is None:
                return display
            destination = encode_markdown_destination_escapes(parsed_target.destination)
            parsed_uri = urlsplit(destination)
            if not parsed_uri.scheme and not parsed_uri.netloc and parsed_uri.path:
                if not local_lookup_allowed:
                    return fallback(original, display_plain or literal(address), address, markdown_hyperlink_fallback)
                local = Path(unquote(parsed_uri.path))
                if not local.is_absolute():
                    local = Path(source_file_path).parent / local
                if not local.is_file():
                    return fallback(original, display_plain or literal(address), address, markdown_hyperlink_fallback)
            canonical_target = None
            if canonicalize_local_docx_targets:
                canonical_target = _canonical_local_docx_target(
                    target_text,
                    source_file_path,
                )
            if canonical_target is None:
                destination = encode_markdown_angle_destination(parsed_target.destination)
                canonical_target = f"<{destination}>{parsed_target.suffix}"
            # ``display`` is the original, validated Markdown label source.
            # Re-encoding its backslashes would change escape/formatting
            # semantics (for example ``\*literal\*``).
            return emit_link(display, canonical_target, original, "markdown")
        return None

    def _replace_wiki_links(segment: str) -> str:
        parts: list[str] = []
        cursor = 0
        index = 0
        while index < len(segment):
            if cancellation_check is not None:
                cancellation_check()
            construct = parse_inline_link(segment, index, image=True)
            if construct is None:
                construct = parse_inline_link(segment, index, image=False)
            if construct is not None:
                index = construct.end
                continue
            embed = match_wiki_embed(segment, index)
            if embed is not None:
                index = embed.end()
                continue
            match = match_wiki_link(segment, index)
            if match is None:
                index += 1
                continue
            if _contains_active_protected_token(match.group(0)):
                index = match.end()
                continue
            parts.append(segment[cursor:index])
            if projection:
                projection.current_link = projection.origin(index, match.end())
            replacement = _replace_wiki(match)
            if literal_projection is not None and replacement not in issued_links:
                replacement = literal_projection(replacement)
            if table_safe and _is_table_context(segment, index):
                replacement = escape_unescaped_pipes(replacement)
            if projection:
                group = 2 if match.group(2) else 1
                raw = match.group(group)
                projection.project_link(
                    index, match.end(), replacement, match.start(group) + len(raw) - len(raw.lstrip()), raw.strip()
                )
            parts.append(replacement)
            index = match.end()
            cursor = index
        parts.append(segment[cursor:])
        return "".join(parts)

    def project_markdown(display: str, target: str, original: str) -> str | None:
        if authored_markdown_link is not None:
            original = authored_markdown_link(original)
        result = _replace_markdown(display, target, original)
        if literal_projection is not None and result not in issued_links:
            return literal_projection(original if result is None else result)
        return result

    def _process_visible(segment: str) -> str:
        result = segment
        # Apply the standard-Markdown policy first.  A DOCX wiki hyperlink is
        # generated as Markdown below and must not then be mistaken for an
        # input link governed by ``markdown_mode`` (notably ``keep``).
        should_process_markdown = (
            literal_projection is not None
            or table_safe
            or markdown_mode in ("extract_text", "extract_address", "remove", "hyperlink")
            or (normalized_target == "docx" and markdown_mode in ("keep", "hyperlink"))
        )
        if should_process_markdown:
            result = _replace_markdown_links(
                result,
                lambda display, target, original: project_markdown(display, target, original),
                projection=projection,
                resource_references=resource_references,
                image_prefix=image_prefix,
                table_safe=table_safe,
                cancellation_check=cancellation_check,
            )
        if projection:
            projection.finish(result)
        if wiki_mode in ("keep", "extract_text", "extract_address", "remove", "resolve", "hyperlink"):
            result = _replace_wiki_links(result)
        return result

    result = _map_visible_markdown(
        text,
        _process_visible,
        projection=projection,
        protect_source_comments=protect_source_comments,
        structural_tables=structural_tables,
        extended_headings=extended_headings,
        cancellation_check=cancellation_check,
        include_front_matter=False,
    )
    logger.debug("Processed non-embed links: input=%d output=%d", len(text), len(result))
    return result
