"""Request-scoped, target-aware Markdown link processing."""

from __future__ import annotations

import logging
import re
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from urllib.parse import unquote

from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links._embed_dispatch import (
    _is_table_context,
    process_single_embed,
    resolve_embedded_links,
)
from docwen_core.links._embed_image import EmbeddedImageMode
from docwen_core.links._markdown_inline import (
    _contains_active_protected_token,
    encode_markdown_destination_escapes,
    escape_markdown_source_literal,
    escape_unescaped_pipes,
    parse_inline_link,
    parse_markdown_destination,
)
from docwen_core.links._markdown_references import parse_markdown_image, parse_resource_label_reference
from docwen_core.links._non_embed import (
    _bare_url_end,
    _map_visible_markdown,
    _process_non_embed_links,
    _split_fenced_code_blocks,
    _visible_markdown_images,
    split_markdown_inline_segments,
)
from docwen_core.links._patterns import RESOURCELESS_IMAGE_CARRIER
from docwen_core.links._wiki import match_wiki_embed, match_wiki_link, wiki_embed_is_image
from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.yaml_tools import yaml_front_matter_end

logger = logging.getLogger(__name__)

_MARKDOWN_IMAGE_SIZE_RE = re.compile(r"^=\s*(\d*)x(\d*)$")
_IMAGE_PLACEHOLDER_RE = re.compile(r"\{\{IMAGE:([^{}\r\n]+)\}\}")


def _image_placeholder_re(image_scope: str | None) -> re.Pattern[str]:
    if image_scope is None:
        return _IMAGE_PLACEHOLDER_RE
    return re.compile(rf"\{{\{{IMAGE@{re.escape(image_scope)}:([^{{}}\r\n]+)\}}\}}")


def _parse_markdown_image_target(target: str) -> tuple[str, int | None, int | None]:
    """Split a Markdown image destination from its optional ``=WxH`` hint."""
    parsed = parse_markdown_destination(target, allow_image_size=True)
    if parsed is None:
        return encode_markdown_destination_escapes(target.strip(" \t\r\n")), None, None
    match = _MARKDOWN_IMAGE_SIZE_RE.fullmatch(parsed.suffix.strip())
    if match is None:
        image_target = parsed.destination
        width = None
        height = None
    else:
        image_target = parsed.destination
        width_text = match.group(1)
        height_text = match.group(2)
        width = int(width_text) if width_text else None
        height = int(height_text) if height_text else None
    return encode_markdown_destination_escapes(image_target), width, height


def _escape_table_image_placeholder_pipes(
    text: str,
    image_scope: str | None,
) -> str:
    """Keep sized image placeholders inside one Markdown table cell."""

    def replace(match: re.Match[str]) -> str:
        if not _is_table_context(text, match.start()):
            return match.group(0)
        payload = re.sub(r"(?<!\\)\|", r"\\|", match.group(1))
        marker = "IMAGE" if image_scope is None else f"IMAGE@{image_scope}"
        return f"{{{{{marker}:{payload}}}}}"

    return _image_placeholder_re(image_scope).sub(replace, text)


def _replace_markdown_images(
    segment: str,
    *,
    mode: str,
    target_format: str,
    source_file_path: str,
    search_dirs: Sequence[str] | None,
    on_not_found: str,
    temp_dir: str | None,
    table_safe: bool,
    image_scope: str | None,
    declared_image: Callable[[str, str], str] | None = None,
    on_missing_embed: Callable[[], None] | None = None,
    cancellation_check: Callable[[], None] | None = None,
    image_projection: Callable[[str, str], str] | None = None,
    projection: MarkdownProjection | None = None,
    heading_labels_only: bool = False,
) -> str:
    """Apply the image policy to inline and defined reference occurrences."""
    normalized_mode = EmbeddedImageMode(mode)
    parts: list[str] = []
    cursor = 0
    for index, construct in _visible_markdown_images(
        segment, cancellation_check=cancellation_check, include_resource_less=image_projection is not None
    ):
        original = segment[index : construct.end]
        in_table = table_safe and _is_table_context(segment, index)
        alt = construct.display_label if construct.display_label is not None else construct.label
        target = construct.target.strip(" \t\r\n")
        if original == RESOURCELESS_IMAGE_CARRIER and image_projection is not None:
            replacement = image_projection(original, original)
        elif normalized_mode is EmbeddedImageMode.EXTRACT_TEXT:
            image_target, _, _ = _parse_markdown_image_target(target)
            replacement = alt.strip() or Path(unquote(image_target)).name
            if target_format == "docx":
                replacement = escape_markdown_source_literal(replacement)
        elif normalized_mode is EmbeddedImageMode.REMOVE:
            replacement = ""
        elif normalized_mode is EmbeddedImageMode.KEEP and target_format == "docx":
            replacement = escape_markdown_source_literal(original)
        elif normalized_mode is EmbeddedImageMode.EMBED and heading_labels_only:
            # Preserve the authored alt grammar, including an empty label.
            replacement = f"![{alt}]()"
        elif normalized_mode is EmbeddedImageMode.EMBED:
            image_target, width, height = _parse_markdown_image_target(target)
            embedded = process_single_embed(
                link_target=image_target,
                original_link=original,
                source_file_path=source_file_path,
                visited_files=None,
                depth=0,
                display_text=alt,
                width=width,
                height=height,
                image_mode=EmbeddedImageMode.EMBED,
                md_mode="keep",
                on_not_found=on_not_found,
                search_dirs=search_dirs,
                temp_dir=temp_dir,
                table_safe=table_safe,
                image_scope=image_scope,
                declared_image=declared_image,
                on_missing_embed=on_missing_embed,
                literal_text=escape_markdown_source_literal if target_format == "docx" else None,
            )
            if embedded is None:
                replacement = original
            elif target_format == "docx" and embedded == original:
                replacement = escape_markdown_source_literal(original)
            else:
                replacement = embedded
                if image_projection is not None and embedded.startswith(f"{{{{IMAGE@{image_scope}:"):
                    replacement = image_projection(original, embedded)
        else:
            replacement = original
        if in_table:
            replacement = escape_unescaped_pipes(replacement)
        parts.append(segment[cursor:index])
        parts.append(replacement)
        if projection:
            projection.edit(index, construct.end, replacement)
        cursor = construct.end

    parts.append(segment[cursor:])
    return "".join(parts)


def _markdown_construct_end(text: str, start: int) -> int | None:
    """Return the end of a Markdown link/image beginning at *start*."""
    construct = parse_inline_link(text, start, image=text.startswith("![", start))
    return None if construct is None else construct.end


def _escaped_markdown_construct_end(text: str, start: int) -> int | None:
    """Return the end of the canonical escaped literal emitted for DOCX."""
    marker = "!\\[" if text.startswith("!\\[", start) else "\\["
    if not text.startswith(marker, start):
        return None
    close_bracket = text.find(r"\]\(", start + len(marker))
    if close_bracket == -1:
        return None
    close_target = text.find(r"\)", close_bracket + 4)
    return None if close_target == -1 else close_target + 2


def _wiki_construct_end(text: str, start: int) -> int | None:
    """Return the end of a wiki link/embed beginning at *start*."""
    if text.startswith("![[", start):
        close = text.find("]]", start + 3)
    elif text.startswith("[[", start):
        close = text.find("]]", start + 2)
    else:
        return None
    return None if close == -1 else close + 2


def _auto_link_bare_urls_in_segment(
    segment: str, cancellation_check: Callable[[], None] | None = None, projection: MarkdownProjection | None = None
) -> str:
    """Turn safe bare HTTP(S) URLs into explicit Markdown links."""
    parts: list[str] = []
    cursor = 0
    index = 0

    while index < len(segment):
        if cancellation_check is not None:
            cancellation_check()
        construct_end = _markdown_construct_end(segment, index)
        if construct_end is None:
            construct_end = _escaped_markdown_construct_end(segment, index)
        if construct_end is None:
            construct_end = _wiki_construct_end(segment, index)
        if construct_end is not None:
            index = construct_end
            continue

        if segment[index] == "<":
            tag_end = segment.find(">", index + 1)
            if tag_end != -1:
                index = tag_end + 1
                continue

        url_end = _bare_url_end(segment, index)
        if url_end is None:
            index += 1
            continue
        end = url_end
        while end < len(segment) and not segment[end].isspace() and segment[end] not in "<>":
            end += 1
        url = segment[index:url_end]
        trailing = segment[url_end:end]
        parts.append(segment[cursor:index])
        parts.append(f"<{url}>{trailing}")
        if projection:
            projection.edit(index, index, "<")
            projection.edit(url_end, url_end, ">")
        cursor = end
        index = end

    parts.append(segment[cursor:])
    return "".join(parts)


def _restore_expansions_with_ranges(
    text: str,
    expansions: dict[str, str],
    projection: MarkdownProjection | None = None,
) -> tuple[str, tuple[tuple[int, int], ...]]:
    """Restore embed tokens and retain their exact output provenance ranges."""
    if not expansions:
        return text, ()
    token_re = re.compile("|".join(re.escape(token) for token in sorted(expansions, key=len, reverse=True)))
    parts: list[str] = []
    ranges: list[tuple[int, int]] = []
    cursor = 0
    output_length = 0
    for match in token_re.finditer(text):
        prefix = text[cursor : match.start()]
        parts.append(prefix)
        output_length += len(prefix)
        expansion = expansions[match.group(0)]
        if projection:
            projection.edit(match.start(), match.end(), expansion)
        start = output_length
        parts.append(expansion)
        output_length += len(expansion)
        ranges.append((start, output_length))
        cursor = match.end()
    parts.append(text[cursor:])
    return "".join(parts), tuple(ranges)


def _visible_markdown_ranges(
    text: str,
    *,
    protect_bare_urls: bool,
    structural_tables: bool = False,
    extended_headings: bool = False,
) -> list[tuple[int, int]]:
    """Return source-position ranges outside renderer-protected atoms."""
    ranges: list[tuple[int, int]] = []
    block_offset = 0
    for block, block_protected in _split_fenced_code_blocks(
        text, extended_headings=extended_headings, front_matter_end=0
    ):
        if not block_protected:
            inline_offset = block_offset
            for segment, inline_protected in split_markdown_inline_segments(
                block,
                protect_bare_urls=protect_bare_urls,
                structural_tables=structural_tables,
                extended_headings=extended_headings,
            ):
                if segment and not inline_protected:
                    ranges.append((inline_offset, inline_offset + len(segment)))
                inline_offset += len(segment)
        block_offset += len(block)
    return ranges


def _crosses_expansion_boundary(
    start: int,
    end: int,
    expansion_ranges: tuple[tuple[int, int], ...],
) -> bool:
    return any(
        start < expansion_start < end or start < expansion_end < end
        for expansion_start, expansion_end in expansion_ranges
    )


def _cross_boundary_construct_spans(
    text: str,
    expansion_ranges: tuple[tuple[int, int], ...],
    *,
    auto_link_bare_url: bool,
    structural_tables: bool = False,
    extended_headings: bool = False,
) -> list[tuple[int, int]]:
    """Find only newly composed constructs that cross an embed boundary."""
    spans: list[tuple[int, int]] = []
    for range_start, range_end in _visible_markdown_ranges(
        text,
        protect_bare_urls=not auto_link_bare_url,
        structural_tables=structural_tables,
        extended_headings=extended_headings,
    ):
        index = range_start
        while index < range_end:
            construct = parse_markdown_image(text, index)
            if construct is None:
                construct = parse_inline_link(text, index, image=False)
            end = construct.end if construct is not None else None
            if end is None:
                wiki_match = match_wiki_embed(text, index)
                if wiki_match is None:
                    wiki_match = match_wiki_link(text, index)
                end = wiki_match.end() if wiki_match is not None else None
            if end is None and auto_link_bare_url:
                end = _bare_url_end(text, index)
            if end is None or end > range_end:
                index += 1
                continue
            if _crosses_expansion_boundary(index, end, expansion_ranges):
                spans.append((index, end))
            index = end
    return spans


def process_markdown_links(
    text: str,
    source_file_path: str,
    *,
    link_config: LinkRuntimeConfig,
    target_format: str = "md",
    temp_dir: str | None = None,
    table_safe: bool = False,
    image_scope: str | None = None,
    image_sources: dict[str, tuple[str, str]] | None = None,
    image_originals: Mapping[str, str] | None = None,
    projection: MarkdownProjection | None = None,
    heading_labels_only: bool = False,
    include_front_matter: bool = True,
    _visited_files: set[str] | None = None,
    _depth: int = 0,
    _canonicalize_local_docx_targets: bool = False,
    _boundary_rescan_remaining: int = 1,
    declared_image: Callable[[str, str], str] | None = None,
    on_missing_embed: Callable[[], None] | None = None,
    declared_wiki_link: Callable[[str, str], str | None] | None = None,
    hyperlink_projection: Callable[[str, str, str, str], str] | None = None,
    literal_projection: Callable[[str], str] | None = None,
    markdown_text_renderer: Callable[[str], str] | None = None,
    local_lookup_allowed: bool = True,
    protect_source_comments: bool = False,
    structural_tables: bool = False,
    extended_headings: bool = False,
    cancellation_check: Callable[[], None] | None = None,
) -> str:
    """Process Markdown links, optionally retaining authored and rendered images by private token."""
    if cancellation_check is not None:
        cancellation_check()
    if not text:
        return text

    # Only the authored document start owns front matter. Later link rewrites
    # and fragments can resemble YAML without becoming new documents.
    end = yaml_front_matter_end(text) if include_front_matter else 0
    front_matter, text = text[:end], text[end:]
    resolved_max_depth = link_config.max_depth
    resolved_image_mode = link_config.embed_wiki_image_mode
    if heading_labels_only:
        # Heading eligibility must be known before any resource is admitted.
        # An unclassified Wiki embed keeps its source spelling as its navigation key.
        def no_image_read(_token: str, _target: str) -> str:
            raise RuntimeError("Heading projection cannot open a resource")

        declared_image = no_image_read

        def visible_target(_token: str, target: str) -> str:
            return target

        declared_wiki_link = visible_target
        local_lookup_allowed = False
        image_originals = {}
        if resolved_image_mode == "embed":
            resolved_image_mode = "extract_text"
    resolved_markdown_image_mode = link_config.embed_markdown_image_mode
    resolved_md_mode = link_config.embed_md_file_mode
    resolved_wiki_mode = link_config.non_embed_wiki_mode
    resolved_markdown_mode = link_config.non_embed_markdown_mode
    resolved_auto_link = link_config.auto_link_bare_url
    resolved_search_dirs = link_config.search_dirs
    resolved_not_found = link_config.file_not_found_mode
    resolved_circular = link_config.circular_reference_mode
    resolved_max_depth_mode = link_config.max_depth_reached_mode
    resolved_detect_circular = link_config.detect_circular
    normalized_target = target_format.strip().lower()
    resolved_source = str(Path(source_file_path).resolve()) if source_file_path else ""

    logger.info(
        "process_markdown_links | source=%s | target=%s | depth<=%d",
        Path(resolved_source).name,
        normalized_target,
        resolved_max_depth,
    )

    protected_expansions: dict[str, str] = {}
    image_aliases = image_sources if image_sources is not None else {}
    image_alias_prefix = f"{{{{DOCWENIMAGE@{image_scope}:"
    image_alias_re = re.compile(re.escape(image_alias_prefix) + r"[0-9]+\}\}")
    retain_image_source = (
        normalized_target == "docx"
        and image_scope is not None
        and (hyperlink_projection is not None or image_sources is not None)
    )

    def project_image(authored: str, embedded: str) -> str:
        alias = f"{image_alias_prefix}{len(image_aliases)}}}}}"
        image_aliases[alias] = (authored, embedded)
        return alias

    def authored_link(original: str) -> str:
        def restore(match: re.Match[str]) -> str:
            source = image_aliases.get(match.group(), (match.group(), ""))[0]
            return image_originals.get(source, source) if image_originals is not None else source

        return image_alias_re.sub(restore, original)

    def _protect_expansion(expanded: str) -> str:
        index = len(protected_expansions)
        token = f"\x00DOCWEN_EMBED_{index}\x00"
        while (
            token in text
            or token in expanded
            or token in protected_expansions
            or any(token in value for value in protected_expansions.values())
        ):
            index += 1
            token = f"\x00DOCWEN_EMBED_{index}\x00"
        protected_expansions[token] = expanded
        return token

    def _process_child(
        inner_content: str,
        inner_source: str,
        inner_visited: set[str] | None,
        inner_depth: int,
        **kwargs: object,
    ) -> str:
        expanded = process_markdown_links(
            inner_content,
            inner_source,
            link_config=link_config,
            target_format=normalized_target,
            temp_dir=temp_dir,
            table_safe=table_safe,
            image_scope=image_scope,
            image_sources=image_sources,
            image_originals=image_originals,
            include_front_matter=False,
            _visited_files=inner_visited,
            _depth=inner_depth,
            _canonicalize_local_docx_targets=True,
            declared_image=declared_image,
            on_missing_embed=on_missing_embed,
            declared_wiki_link=declared_wiki_link,
            local_lookup_allowed=local_lookup_allowed,
            literal_projection=literal_projection,
            markdown_text_renderer=markdown_text_renderer,
            hyperlink_projection=hyperlink_projection if normalized_target != "docx" else None,
            protect_source_comments=protect_source_comments,
            structural_tables=structural_tables,
            extended_headings=extended_headings,
            cancellation_check=cancellation_check,
        )
        if kwargs.get("table_safe"):
            from docwen_core.links._embed_md import _make_table_safe

            expanded = _make_table_safe(expanded)
        return _protect_expansion(expanded)

    def _resolve_embeds(segment: str, base: int = 0) -> str:
        if "![[" not in segment:
            return segment
        parts: list[str] = []
        cursor = 0
        index = 0
        while index < len(segment):
            if cancellation_check is not None:
                cancellation_check()
            construct = parse_markdown_image(segment, index)
            if construct is None:
                construct = parse_inline_link(segment, index, image=False)
            if construct is None and image_originals is not None:
                construct = parse_resource_label_reference(segment, index)
            if (
                construct is not None
                and not construct.is_image
                and image_originals is not None
                and "![[" in construct.label
            ):
                # The label is visible, the URL and title are metadata.
                label_start = index + 1
                label_end = label_start + len(construct.label)
                parts.extend((segment[cursor:label_start], _resolve_embeds(construct.label, base + label_start)))
                cursor = label_end
                index = construct.end
                continue
            if construct is not None:
                index = construct.end
                continue
            # A Wiki navigation owns its entire display label, including embed-like text.
            navigation = match_wiki_link(segment, index)
            if navigation is not None:
                index = navigation.end()
                continue
            match = match_wiki_embed(segment, index)
            if match is None:
                index += 1
                continue
            if _contains_active_protected_token(match.group(0)):
                index = match.end()
                continue
            parts.append(segment[cursor:index])
            original = match.group(0)
            in_table = table_safe and _is_table_context(segment, index)
            if (
                heading_labels_only
                and link_config.embed_wiki_image_mode == "embed"
                and not wiki_embed_is_image(match.group(1))
            ):
                parts.append(escape_markdown_source_literal(original))
                cursor = index = match.end()
                continue
            replacement = resolve_embedded_links(
                original,
                resolved_source,
                visited_files=_visited_files,
                depth=_depth,
                max_depth=resolved_max_depth,
                image_mode=resolved_image_mode,
                md_mode=resolved_md_mode,
                on_not_found=resolved_not_found,
                on_circular=resolved_circular,
                on_max_depth=resolved_max_depth_mode,
                detect_circular=resolved_detect_circular,
                search_dirs=resolved_search_dirs,
                temp_dir=temp_dir,
                table_safe=in_table,
                image_scope=image_scope,
                process_links=_process_child,
                _table_context_scoped=True,
                structural_tables=structural_tables,
                extended_headings=extended_headings,
                declared_image=declared_image,
                on_missing_embed=on_missing_embed,
                literal_text=escape_markdown_source_literal if normalized_target == "docx" else None,
            )
            if normalized_target == "docx" and replacement == original:
                replacement = escape_markdown_source_literal(original)
            elif retain_image_source and replacement.startswith(f"{{{{IMAGE@{image_scope}:"):
                replacement = project_image(original, replacement)
            if in_table:
                replacement = escape_unescaped_pipes(replacement)
            if projection:
                projection.edit(base + index, base + match.end(), replacement)
            parts.append(replacement)
            index = match.end()
            cursor = index
        parts.append(segment[cursor:])
        return "".join(parts)

    initial_text = text
    if resolved_auto_link and normalized_target == "docx":
        initial_text = _map_visible_markdown(
            initial_text,
            lambda segment: _auto_link_bare_urls_in_segment(segment, cancellation_check, projection),
            projection=projection,
            protect_bare_urls=False,
            structural_tables=structural_tables,
            extended_headings=extended_headings,
            include_front_matter=False,
            protect_source_comments=protect_source_comments,
            cancellation_check=cancellation_check,
        )

    result = _map_visible_markdown(
        initial_text,
        _resolve_embeds,
        projection=projection,
        structural_tables=structural_tables,
        extended_headings=extended_headings,
        include_front_matter=False,
        protect_source_comments=protect_source_comments,
        cancellation_check=cancellation_check,
    )
    result = _map_visible_markdown(
        result,
        lambda segment: _replace_markdown_images(
            segment,
            projection=projection,
            mode=str(resolved_markdown_image_mode),
            declared_image=declared_image,
            target_format=normalized_target,
            source_file_path=resolved_source,
            search_dirs=resolved_search_dirs,
            on_not_found=resolved_not_found,
            on_missing_embed=on_missing_embed,
            temp_dir=temp_dir,
            table_safe=table_safe,
            image_scope=image_scope,
            cancellation_check=cancellation_check,
            image_projection=project_image if retain_image_source else None,
            heading_labels_only=heading_labels_only,
        ),
        projection=projection,
        include_front_matter=False,
        protect_source_comments=protect_source_comments,
        structural_tables=structural_tables,
        extended_headings=extended_headings,
        cancellation_check=cancellation_check,
    )
    result = _process_non_embed_links(
        result,
        projection=projection,
        source_file_path=resolved_source,
        local_lookup_allowed=local_lookup_allowed,
        literal_projection=literal_projection,
        markdown_text_renderer=markdown_text_renderer,
        hyperlink_projection=hyperlink_projection,
        authored_markdown_link=authored_link if image_aliases else None,
        resource_references=image_originals is not None,
        image_prefix=image_alias_prefix if image_aliases else None,
        wiki_mode=resolved_wiki_mode,
        wiki_hyperlink_fallback=link_config.wiki_hyperlink_fallback,
        markdown_hyperlink_fallback=link_config.markdown_hyperlink_fallback,
        markdown_mode=resolved_markdown_mode,
        search_dirs=resolved_search_dirs,
        target_format=normalized_target,
        on_not_found=resolved_not_found,
        canonicalize_local_docx_targets=_canonicalize_local_docx_targets,
        table_safe=table_safe,
        declared_wiki_link=declared_wiki_link,
        protect_source_comments=protect_source_comments,
        structural_tables=structural_tables,
        extended_headings=extended_headings,
        cancellation_check=cancellation_check,
    )
    if image_aliases and image_sources is None:
        result = image_alias_re.sub(lambda match: image_aliases.get(match.group(), ("", match.group()))[1], result)
    if table_safe:
        result = _escape_table_image_placeholder_pipes(result, image_scope)
    result, expansion_ranges = _restore_expansions_with_ranges(
        result,
        protected_expansions,
        projection,
    )
    if projection:
        projection.finish(result)

    if expansion_ranges and _boundary_rescan_remaining > 0:
        boundary_points = {point for expansion_range in expansion_ranges for point in expansion_range}
        seen_states: set[tuple[str, tuple[int, ...]]] = set()
        while True:
            if cancellation_check is not None:
                cancellation_check()
            boundary_ranges = tuple((point, point) for point in sorted(boundary_points))
            spans = _cross_boundary_construct_spans(
                result,
                boundary_ranges,
                auto_link_bare_url=(resolved_auto_link and normalized_target == "docx"),
                structural_tables=structural_tables,
                extended_headings=extended_headings,
            )
            if not spans:
                break
            state = (result, tuple(sorted(boundary_points)))
            if state in seen_states:
                raise RuntimeError("Cross-boundary link processing did not converge")
            seen_states.add(state)

            start, end = spans[0]
            span_in_table = table_safe and _is_table_context(result, start)
            replacement = process_markdown_links(
                result[start:end],
                resolved_source,
                link_config=link_config,
                target_format=normalized_target,
                temp_dir=temp_dir,
                table_safe=False,
                image_scope=image_scope,
                image_sources=image_sources,
                image_originals=image_originals,
                include_front_matter=False,
                _visited_files=_visited_files,
                _depth=_depth,
                _canonicalize_local_docx_targets=(_canonicalize_local_docx_targets),
                _boundary_rescan_remaining=0,
                structural_tables=structural_tables,
                extended_headings=extended_headings,
                declared_image=declared_image,
                on_missing_embed=on_missing_embed,
                declared_wiki_link=declared_wiki_link,
                local_lookup_allowed=local_lookup_allowed,
                literal_projection=literal_projection,
                markdown_text_renderer=markdown_text_renderer,
                hyperlink_projection=hyperlink_projection,
                protect_source_comments=protect_source_comments,
                cancellation_check=cancellation_check,
            )
            if span_in_table:
                replacement = escape_unescaped_pipes(replacement)

            delta = len(replacement) - (end - start)
            shifted_points = {
                point if point < start else point + delta for point in boundary_points if point < start or point > end
            }
            shifted_points.update((start, start + len(replacement)))
            boundary_points = shifted_points
            result = result[:start] + replacement + result[end:]
            if projection:
                projection.edit(start, end, replacement)
                projection.finish(result)

    logger.info("process_markdown_links complete")
    return front_matter + result
