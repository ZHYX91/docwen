"""Wiki source recognition shared by projection and declared-input admission."""

from __future__ import annotations

import re
from collections.abc import Iterator

from docwen_core.links._markdown_inline import _is_backslash_escaped
from docwen_core.links._patterns import IMAGE_EXTENSIONS, WIKI_EMBED_PATTERN

_EMBED = re.compile(WIKI_EMBED_PATTERN)
_LINK = re.compile(WIKI_EMBED_PATTERN[1:])


def match_wiki_embed(text: str, start: int, end: int | None = None) -> re.Match[str] | None:
    """Match an embed only when its exclamation mark is source syntax."""
    if not text.startswith("![[", start) or _is_backslash_escaped(text, start):
        return None
    return _EMBED.match(text, start, len(text) if end is None else end)


def match_wiki_link(text: str, start: int, end: int | None = None) -> re.Match[str] | None:
    """An escaped bang may precede navigation; an escaped bracket cannot."""
    if not text.startswith("[[", start) or _is_backslash_escaped(text, start):
        return None
    if start > 0 and text[start - 1] == "!" and not _is_backslash_escaped(text, start - 1):
        return None
    return _LINK.match(text, start, len(text) if end is None else end)


def iter_wiki_embeds(text: str) -> Iterator[re.Match[str]]:
    """Retain source offsets while excluding escaped embed spellings."""
    for match in _EMBED.finditer(text):
        if not _is_backslash_escaped(text, match.start()):
            yield match


def wiki_embed_is_image(target: str) -> bool:
    """Only explicit image paths are independent of the host's binding decision."""
    path = target.strip().partition("#")[0].partition("?")[0]
    return path.lower().endswith(tuple(IMAGE_EXTENSIONS))
