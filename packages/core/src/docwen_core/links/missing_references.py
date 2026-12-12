"""Visible, unresolved Markdown reference images in one original source segment."""

from collections.abc import Callable, Iterator

from docwen_core.links._markdown_inline import (
    MarkdownInlineLink,
    _is_backslash_escaped,
    _is_valid_reference_definition_label,
    _link_label_close,
)
from docwen_core.links._source_ownership import _collect_source_owners
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.result import DiagnosticRange
from docwen_core.yaml_tools import yaml_front_matter_end


def missing_image_references(
    source: str,
    extensions: MarkdownExtensions,
    *,
    offset: int = 0,
    cancellation_check: Callable[[], None] | None = None,
) -> Iterator[DiagnosticRange]:
    """Use the same protected regions and the same document-local definition index as rendering."""
    if "![" not in source:
        return
    start = yaml_front_matter_end(source)
    constructs: dict[int, MarkdownInlineLink] = {}
    owners = _collect_source_owners(
        source,
        body_start=start,
        constructs=constructs,
        structural_tables=extensions.structural_tables,
        extended_headings=extensions.extended_headings,
        cancellation_check=cancellation_check,
    )
    cursor = 0
    while (start := source.find("![", start)) >= 0:
        if cancellation_check:
            cancellation_check()
        while cursor < len(owners) and owners[cursor].end <= start:
            cursor += 1
        if cursor < len(owners) and owners[cursor].start <= start:
            link = constructs.get(owners[cursor].start)
            start = link.end if link and link.is_image else owners[cursor].end
            continue
        token_start = start
        start += 2
        if source.startswith("[", start) or _is_backslash_escaped(source, token_start):
            continue
        # Reference-label syntax is limited to 500 units. Keep invalid openers
        # from repeatedly scanning the remaining document.
        label = source[token_start : token_start + 1008]
        close = _link_label_close(label, 1)
        if close is None or label.startswith("(", close + 1):
            continue
        reference = label[2:close]
        end = close + 1
        if label.startswith("[", end):
            tail = _link_label_close(label, end)
            if tail is None:
                continue
            reference = label[end + 1 : tail] or reference
            end = tail + 1
        if not reference.strip() or not _is_valid_reference_definition_label(reference):
            continue
        start = token_start + end
        yield DiagnosticRange(offset + token_start, offset + start)
