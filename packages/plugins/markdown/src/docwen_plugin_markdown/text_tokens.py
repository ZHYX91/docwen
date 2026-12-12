"""Convert Markdown text leaves to visible prose after syntax classification."""

from __future__ import annotations

import re
from html import unescape
from html.entities import html5
from typing import Any

# CommonMark references require a semicolon. HTML's permissive legacy
# prefix matching would otherwise corrupt literals such as &notknown;.
_REFERENCE = re.compile(r"&(?:#[0-9]{1,7}|#[xX][0-9a-fA-F]{1,6}|[A-Za-z][A-Za-z0-9]{1,31});")


def _decode(match: re.Match[str]) -> str:
    reference = match[0]
    if reference[1] == "#":
        return unescape(reference) or "\N{REPLACEMENT CHARACTER}"
    return html5.get(reference[1:], reference)


def visible_text(token: dict[str, Any]) -> str:
    """Decode only a single Markdown text token, never a joined or reparsed string.

    Mistune terminates a token at an escaped ampersand. Joining first would
    silently turn a literal escaped reference into a decoded character.
    """
    value = token.get("raw") or token.get("text") or ""
    if token.get("type") != "text" or token.get("_literal_text") or "&" not in value:
        return value
    return _REFERENCE.sub(_decode, value)


def literal_text(value: str) -> dict[str, Any]:
    """An already-projected label or generated text has no entity syntax."""
    return {"type": "text", "raw": value, "_literal_text": True}
