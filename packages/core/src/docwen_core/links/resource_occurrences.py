"""Project the selected Markdown source owners into Machine resource requests."""

from __future__ import annotations

import re
from bisect import bisect_right
from collections.abc import Callable
from dataclasses import dataclass
from urllib.parse import unquote

from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links._block_context import MAX_BLOCK_DEPTH, MarkdownBlockContext
from docwen_core.links._data_uri import InlineImageBudget
from docwen_core.links._markdown_inline import (
    MarkdownInlineLink,
    _is_backslash_escaped,
    _link_label_close,
    escape_markdown_source_literal,
    parse_markdown_destination,
)
from docwen_core.links._markdown_references import MarkdownReferenceDefinition, _reference_image_target
from docwen_core.links._non_embed import markdown_label_mode
from docwen_core.links._patterns import RESOURCELESS_IMAGE_CARRIER
from docwen_core.links._source_document import _context_lines, markdown_heading_ranges
from docwen_core.links._source_ownership import _collect_source_owners
from docwen_core.links._wiki import match_wiki_embed, match_wiki_link, wiki_embed_is_image
from docwen_core.markdown_analysis import (
    MAX_REQUESTS,
    MAX_TARGET_LENGTH,
    MarkdownAnalysisError,
    RequestKind,
    RequestSyntax,
    ResourceOccurrence,
)
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.result import DiagnosticRange
from docwen_core.yaml_tools import yaml_front_matter_end

_MAX_CONTAINER_DEPTH = 128


def validate_container_depth(
    text: str, extensions: MarkdownExtensions, cancellation_check: Callable[[], None] | None = None
) -> None:
    """Check authored Markdown nesting before renderer depth truncation, only for 2.1.

    Each quote, list-item prefix and containing link contributes one level.
    Punctuation in a literal, comment, or front matter cannot open a container.
    """
    if (
        sum(text.count(marker) for marker in ">-+*.)") <= MAX_BLOCK_DEPTH
        and text.count("[") <= _MAX_CONTAINER_DEPTH - MAX_BLOCK_DEPTH
    ):
        return
    front = yaml_front_matter_end(text)
    constructs: dict[int, MarkdownInlineLink] = {}
    owners = _collect_source_owners(
        text,
        body_start=front,
        structural_tables=extensions.structural_tables,
        extended_headings=extensions.extended_headings,
        constructs=constructs,
        max_inline_depth=_MAX_CONTAINER_DEPTH,
        cancellation_check=cancellation_check,
    )
    # The ordinary source projection deliberately matches Mistune's 20 levels.
    # This independent ceiling must see one level beyond the admission limit.
    rows = _context_lines(
        text,
        owners,
        front_matter_end=front,
        extended_headings=extensions.extended_headings,
        context=MarkdownBlockContext(extended_headings=extensions.extended_headings, max_depth=MAX_BLOCK_DEPTH + 1),
    )
    links = iter(
        owner.start
        for owner in owners
        if owner.kind == "link_metadata" and owner.start in constructs and not constructs[owner.start].is_image
    )
    start = next(links, None)
    active: list[int] = []
    end = 0
    for row in rows:
        if cancellation_check is not None:
            cancellation_check()
        end += row.content_start + len(row.content)
        depth = len(row.containers)
        if depth > MAX_BLOCK_DEPTH:
            raise MarkdownAnalysisError("markdown_container_depth_exceeded")
        while start is not None and start < end:
            while active and active[-1] <= start:
                active.pop()
            active.append(constructs[start].end)
            if depth + len(active) > _MAX_CONTAINER_DEPTH:
                raise MarkdownAnalysisError("markdown_container_depth_exceeded")
            start = next(links, None)


def reference_label_source(token: str) -> str:
    """Return the original alt label of an already verified reference image."""
    close = _link_label_close(token, 1) if token.startswith("![") else None
    if close is None or (
        close + 1 != len(token) and (token[close + 1] != "[" or _link_label_close(token, close + 1) != len(token) - 1)
    ):
        raise MarkdownAnalysisError("reference_label_invalid")
    return token[2:close]


def _require_local(target: str) -> None:
    if len(target) > MAX_TARGET_LENGTH:
        raise MarkdownAnalysisError("occurrence_target_invalid")
    decoded = unquote(target).strip()
    if not decoded or decoded.startswith(("/", "\\")) or re.match(r"[a-zA-Z][a-zA-Z0-9+.-]*:", decoded):
        raise MarkdownAnalysisError("nonlocal_resource_target")


def _image_target(
    text: str,
    start: int,
    image: MarkdownInlineLink,
    definition: MarkdownReferenceDefinition | None,
    offset: int,
    inline_budget: InlineImageBudget,
) -> tuple[DiagnosticRange, str] | None:
    if definition is not None:
        angle = definition.target.startswith("<")
        target_start = definition.target_start + int(angle)
        raw = definition.target[1:-1] if angle else definition.target
        target = image.target[1:-1]
    else:
        destination = parse_markdown_destination(image.target, allow_image_size=True)
        if destination is None:
            raise MarkdownAnalysisError("image_destination_invalid")
        raw = destination.destination
        trimmed = image.target.lstrip(" \t\r\n")
        target_start = start + 4 + len(image.label) + len(image.target) - len(trimmed) + int(trimmed.startswith("<"))
        target = _reference_image_target(raw)[1:-1]
    if not raw and text[start : image.end] == RESOURCELESS_IMAGE_CARRIER:
        return None
    if text[target_start : target_start + len(raw)] != raw:
        raise MarkdownAnalysisError("image_destination_range_invalid")
    if target.startswith("data:"):
        inline_budget.validate(target)
        return None
    _require_local(target)
    return DiagnosticRange(offset + target_start, offset + target_start + len(raw)), target


def _wiki(
    text: str,
    start: int,
    end: int,
    segment_id: str,
    offset: int,
    *,
    images: bool,
    navigation: bool,
) -> ResourceOccurrence | None:
    embed = text[start] == "!"
    if (embed and not images) or (not embed and not navigation):
        return None
    if not embed and start and text[start - 1] == "@" and not _is_backslash_escaped(text, start - 1):
        # Semantic references stay literal when the dialect disables them.
        return None
    # The final bracket can belong to the outer Markdown label. Matching
    # against the entire suffix would consume it as Wiki alias text.
    match = match_wiki_embed(text, start, end) if embed else match_wiki_link(text, start, end)
    if match is None or match.end() != end:
        raise MarkdownAnalysisError("wiki_range_invalid")
    raw = match.group(1)
    target = raw.strip()
    if not target or target.startswith("#"):
        return None
    _require_local(target)
    kind: RequestKind = "wiki_navigation"
    if embed:
        kind = "image" if wiki_embed_is_image(target) else "wiki_embed"
    target_start = offset + match.start(1) + len(raw) - len(raw.lstrip())
    return ResourceOccurrence(
        segment_id,
        kind,
        "wiki",
        DiagnosticRange(offset + start, offset + end),
        DiagnosticRange(target_start, target_start + len(target)),
        target,
    )


def wiki_embed_uses_authored_heading(token: str) -> bool:
    """Bind an ambiguous Wiki image to the same heading key as its literal counterpart."""
    match = match_wiki_embed(token, 0)
    return match is not None and match.end() == len(token) and not wiki_embed_is_image(match.group(1))


@dataclass(frozen=True, slots=True)
class BodyEdit:
    """A non-consuming source owner and its literal Word projection."""

    start: int
    end: int
    replacement: str
    warning: str = ""
    note_indent: bool = False


def _label_action(link: MarkdownInlineLink, config: LinkRuntimeConfig) -> tuple[str, str]:
    target = link.target.strip()
    parsed = parse_markdown_destination(target)
    address = parsed.destination if parsed else target
    mode = markdown_label_mode(
        address,
        config.non_embed_markdown_mode,
        config.markdown_hyperlink_fallback,
        internal=True,
        local_lookup_allowed=False,
    )
    return mode, address


def _label_edit(
    text: str,
    start: int,
    link: MarkdownInlineLink,
    config: LinkRuntimeConfig,
    pending: list[tuple[str, BodyEdit]],
) -> BodyEdit | None:
    """Decide the outer link before requesting anything owned by its label."""
    if "![" not in link.label:
        return None
    mode, address = _label_action(link, config)
    conditional = (
        mode == "hyperlink" and address.startswith("#") and config.markdown_hyperlink_fallback != "extract_text"
    )
    if conditional:
        mode = config.markdown_hyperlink_fallback
    if mode not in ("remove", "extract_address", "keep"):
        return None
    visible = "" if mode == "remove" else address if mode == "extract_address" else text[start : link.end]
    edit = BodyEdit(start, link.end, escape_markdown_source_literal(visible), "navigation" if conditional else "")
    if conditional:
        pending.append((unquote(address[1:]), edit))
        return None
    return edit


def body_edits(
    text: str,
    *,
    extensions: MarkdownExtensions,
    link_config: LinkRuntimeConfig,
    unused_notes: list[tuple[int, int]],
    heading_keys: Callable[[list[BodyEdit]], set[str]],
    note_indents: dict[int, int] | None = None,
    cancellation_check: Callable[[], None] | None = None,
) -> list[BodyEdit]:
    """Freeze ranges omitted by the writer before any embedded path is resolved."""
    edits = [BodyEdit(a, b, re.sub(r"[^\r\n]", "", text[a:b])) for a, b in unused_notes]
    label_can_disappear = link_config.non_embed_markdown_mode in ("keep", "extract_address", "remove") or (
        link_config.non_embed_markdown_mode == "hyperlink" and link_config.markdown_hyperlink_fallback != "extract_text"
    )
    if "%%" not in text and not (label_can_disappear and "![" in text) and not re.search(r"!\[\[\s*#", text):
        return edits
    constructs: dict[int, MarkdownInlineLink] = {}
    owners = _collect_source_owners(
        text,
        body_start=yaml_front_matter_end(text),
        structural_tables=extensions.structural_tables,
        extended_headings=extensions.extended_headings,
        note_indents=note_indents,
        constructs=constructs,
        max_inline_depth=_MAX_CONTAINER_DEPTH,
        cancellation_check=cancellation_check,
    )
    pending: list[tuple[str, BodyEdit]] = []
    skip = note_index = 0
    for owner in owners:
        start = owner.start
        if start < skip:
            continue
        while note_index < len(unused_notes) and unused_notes[note_index][1] <= start:
            note_index += 1
        if note_index < len(unused_notes) and start >= unused_notes[note_index][0]:
            continue
        edit = None
        link = constructs.get(start)
        if owner.kind == "link_metadata" and link:
            if link.is_image:
                skip = link.end
                continue
            edit = _label_edit(text, start, link, link_config, pending)
        elif owner.kind == "comment" and text.startswith("%%", start):
            # Inline Obsidian comments are literal outside the block-comment dialect.
            token = text[start : owner.end]
            if "![" in token or "[[" in token:
                edit = BodyEdit(start, owner.end, escape_markdown_source_literal(token))
        elif (
            owner.kind == "wikilink" and text.startswith("![[", start) and link_config.embed_wiki_image_mode == "embed"
        ):
            match = match_wiki_embed(text, start, owner.end)
            if match and match.group(1).strip().startswith("#"):
                edit = BodyEdit(start, owner.end, escape_markdown_source_literal(match.group()), "local_embed")
        if edit is not None:
            edits.append(edit)
            skip = edit.end
    edits.sort(key=lambda edit: edit.start)
    if not pending:
        return edits
    # Literal embeds, protected comments and other fixed actions can change
    # heading text. Decide conditional labels only after these are known.
    keys = heading_keys(edits)

    def apply_fallbacks(visible: set[str]) -> list[BodyEdit]:
        # A whole-label fallback supersedes every edit inside that label.
        merged = [*edits, *(edit for key, edit in pending if key not in visible)]
        result: list[BodyEdit] = []
        for edit in sorted(merged, key=lambda edit: edit.start):
            if not result or edit.start >= result[-1].end:
                result.append(edit)
        return result

    if all(key in keys for key, _ in pending):
        return edits
    result = apply_fallbacks(keys)
    # A missing link inside a heading can change that heading's slug. Resolve
    # links in prose against the actual fallback, without recursively rewriting
    # headings whose targets would themselves change as a consequence.
    headings = markdown_heading_ranges(
        text, extended_headings=extensions.extended_headings, structural_tables=extensions.structural_tables
    )
    dependencies = set()
    for key, edit in pending:
        pos = bisect_right(headings, edit.start, key=lambda heading: heading.text_start) - 1
        if pos >= 0 and edit.start < headings[pos].text_end:
            dependencies.add(key)
    if dependencies - keys:
        projected = heading_keys(result)
        if dependencies & (projected ^ keys):
            raise MarkdownAnalysisError("markdown_heading_dependency_ambiguous")
        result = apply_fallbacks(projected)
    return result


def resource_occurrences(
    text: str,
    *,
    segment_id: str,
    offset: int,
    extensions: MarkdownExtensions,
    link_config: LinkRuntimeConfig,
    field: bool = False,
    note_indents: dict[int, int] | None = None,
    inline_budget: InlineImageBudget | None = None,
    cancellation_check: Callable[[], None] | None = None,
) -> tuple[ResourceOccurrence, ...]:
    """Read one complete segment or one selected YAML scalar at its global code-point base."""
    if cancellation_check is not None:
        cancellation_check()
    wiki_images = not field and link_config.embed_wiki_image_mode == "embed"
    markdown_images = not field and link_config.embed_markdown_image_mode == "embed"
    navigation = link_config.non_embed_wiki_mode in {"hyperlink", "resolve"}
    if not (wiki_images or markdown_images or navigation):
        return ()
    definitions: dict[str, MarkdownReferenceDefinition] = {}
    constructs: dict[int, MarkdownInlineLink] = {}
    body_start = 0 if field else yaml_front_matter_end(text)

    def scan(source: str):
        return _collect_source_owners(
            source,
            body_start=body_start,
            structural_tables=extensions.structural_tables,
            extended_headings=extensions.extended_headings,
            references=definitions,
            constructs=constructs,
            note_indents=note_indents,
            max_inline_depth=_MAX_CONTAINER_DEPTH,
            cancellation_check=cancellation_check,
        )

    owners = scan(text)
    # An earlier inline comment may hide a block definition. Recollect first
    # definitions without it while preserving every original code-point offset.
    if definitions and any(owner.kind == "comment" for owner in owners):
        masked: list[str] = []
        cursor = 0
        for owner in owners:
            if owner.kind == "comment":
                masked.append(text[cursor : owner.start])
                masked.append(re.sub(r"[^\r\n]", ".", text[owner.start : owner.end]))
                cursor = owner.end
        masked.append(text[cursor:])
        definitions.clear()
        constructs.clear()
        owners = scan("".join(masked))

    result: list[ResourceOccurrence] = []
    if inline_budget is None:
        inline_budget = InlineImageBudget()
    reference_targets: dict[str, tuple[DiagnosticRange, str] | None] = {}
    image_end = link_end = 0
    for owner in owners:
        if cancellation_check is not None:
            cancellation_check()
        start = owner.start
        if start < image_end:
            continue
        if owner.kind == "link_metadata" and start in constructs:
            construct = constructs[start]
            if not construct.is_image:
                action, _ = _label_action(construct, link_config)
                if action != "extract_text":
                    link_end = max(link_end, construct.end)
                if action in ("keep", "remove", "extract_address"):
                    image_end = construct.end
                continue
            image_end = construct.end
            if not markdown_images:
                continue
            syntax: RequestSyntax = "inline"
            definition_range = None
            definition_prefixes = ()
            label = construct.reference_label
            if label is None:
                destination = _image_target(text, start, construct, None, offset, inline_budget)
            else:
                definition = definitions[label]
                tail = start + 3 + len(construct.label)
                syntax = "shortcut" if tail == image_end else "collapsed" if text.startswith("[]", tail) else "full"
                definition_range = DiagnosticRange(offset + definition.start, offset + definition.end)
                definition_prefixes = definition.label_prefixes
                if label not in reference_targets:
                    reference_targets[label] = _image_target(text, start, construct, definition, offset, inline_budget)
                destination = reference_targets[label]
            if destination is None:
                continue
            target_range, target = destination
            item = ResourceOccurrence(
                segment_id,
                "image",
                syntax,
                DiagnosticRange(offset + start, offset + image_end),
                target_range,
                target,
                definition_range,
                construct.reference_prefixes,
                definition_prefixes,
            )
        elif owner.kind == "wikilink":
            item = _wiki(
                text,
                start,
                owner.end,
                segment_id,
                offset,
                images=wiki_images,
                navigation=navigation and start >= link_end,
            )
        else:
            continue
        if item is not None:
            if len(result) >= MAX_REQUESTS:
                raise MarkdownAnalysisError("request_limit_exceeded")
            result.append(item)
    return tuple(result)
