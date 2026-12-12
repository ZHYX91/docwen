"""Markdown utility functions for filename sanitization and link formatting.

F-I2b-004: ``format_sanitized_image_link`` — style-aware image link formatting with
           filename sanitization (distinct from the simpler
           ``export_semantics.format_image_link`` which takes ``(alt, target, style)``
           without sanitization).
"""

from __future__ import annotations

import logging
import re
import string
import urllib.parse

from docwen_core.text.markdown_literal import escape_markdown_literal

logger = logging.getLogger(__name__)

# ── Sanitization patterns ────────────────────────────────────────────────

# File-system illegal characters (Windows + cross-platform)
_FS_ILLEGAL_RE = re.compile(r'[\\/:*?"<>|]')
# Wiki link syntax-sensitive characters (Obsidian / Logseq common subset)
_WIKI_SENSITIVE_RE = re.compile(r"[\[\]|#^]")
# Consecutive whitespace compression
_MULTI_SPACE_RE = re.compile(r"\s+")


def sanitize_filename(name: str) -> str:
    """Replace file-system-illegal characters with ``_``, compress whitespace,
    and strip leading/trailing dots and spaces.

    Does **not** apply URL percent-encoding — that is the caller's
    responsibility when constructing a Markdown link URL.
    """
    name = _FS_ILLEGAL_RE.sub("_", name)
    name = _MULTI_SPACE_RE.sub(" ", name)
    return name.strip(". ")


def sanitize_for_wiki_link(name: str) -> str:
    """Sanitize a filename for use inside a wiki-style link (``[[ ]]`` / ``![[ ]]``).

    Applies :func:`sanitize_filename` first, then strips characters that
    have special meaning in wiki link syntax (``[ ] | # ^``).
    """
    name = sanitize_filename(name)
    return _WIKI_SENSITIVE_RE.sub("", name)


# ── Image link formatting ────────────────────────────────────────────────

_VALID_LINK_STYLES = frozenset({"wiki_embed", "wiki_link", "markdown_embed", "markdown_link"})


# A generated filename is already the artifact's declared identity. Escape
# Wiki delimiters, including literal percent signs, rather than deleting them.
_WIKI_FILENAME_ESCAPES = str.maketrans({char: f"%{ord(char):02X}" for char in "%[]|#^&"})


def format_sanitized_image_link(
    filename: str,
    style: str = "wiki_embed",
) -> str:
    """Link a producer-owned filename using its portable filesystem spelling."""
    if style not in _VALID_LINK_STYLES:
        logger.debug("Unknown link style %r, falling back to wiki_embed", style)
        style = "wiki_embed"

    name = sanitize_filename(filename)
    prefix = "!" if style.endswith("_embed") else ""
    if style.startswith("wiki_"):
        return f"{prefix}[[{name.translate(_WIKI_FILENAME_ESCAPES)}]]"
    return f"{prefix}[{escape_markdown_literal(name)}]({urllib.parse.quote(name)})"


def format_md_file_link(
    filename: str,
    style: str = "wiki_embed",
) -> str:
    """Link a generated Markdown file. Only Wiki syntax can embed a note."""
    return format_sanitized_image_link(filename, "markdown_link" if style == "markdown_embed" else style)


def encode_markdown_table_cell(value: str) -> str:
    """Encode one native plain-text cell exactly once at serialization.

    Backslashes and inline syntax remain visible text, pipes cannot add a
    column, and source line breaks become explicit in-cell breaks. The input
    is raw cell text, never previously escaped Markdown. CommonMark escapes
    preserve the distinction between a literal angle bracket and authored
    entity spelling without requiring an HTML decode in downstream writers.
    """
    text = value.replace("\r\n", "\n").replace("\r", "\n").replace("\v", "\n")
    parts: list[str] = []
    for char in text:
        if char == "\n":
            parts.append("<br>")
        elif char in string.punctuation:
            parts.append("\\" + char)
        else:
            parts.append(char)
    return "".join(parts)
