"""Wiki embed recognition (F-H2-023) and optional pixel dimensions (F-H2-024)."""

from __future__ import annotations

import re

import pytest

from docwen_core.links import WIKI_EMBED_PATTERN, WIKI_EMBED_SIZE_PATTERN

pytestmark = pytest.mark.unit


class TestWikiEmbedPattern:
    """Verify that the canonical ``WIKI_EMBED_PATTERN`` matches all expected
    wiki-embed syntax variants."""

    _RE = re.compile(WIKI_EMBED_PATTERN)

    def test_simple_embed(self) -> None:
        m = self._RE.search("![[file.md]]")
        assert m is not None
        assert m.group(1).strip() == "file.md"
        assert m.group(2) is None

    def test_embed_with_display_text(self) -> None:
        m = self._RE.search("![[file.md|display text]]")
        assert m is not None
        assert m.group(1).strip() == "file.md"
        assert m.group(2).strip() == "display text"

    def test_embed_with_heading(self) -> None:
        m = self._RE.search("![[file.md#section]]")
        assert m is not None
        assert m.group(1).strip() == "file.md#section"

    def test_embed_with_heading_and_display(self) -> None:
        m = self._RE.search("![[file.md#section|alt]]")
        assert m is not None
        assert m.group(1).strip() == "file.md#section"
        assert m.group(2).strip() == "alt"

    def test_embed_with_block_id(self) -> None:
        m = self._RE.search("![[file.md#^abc123]]")
        assert m is not None
        assert m.group(1).strip() == "file.md#^abc123"

    def test_embed_with_image(self) -> None:
        m = self._RE.search("![[photo.png]]")
        assert m is not None
        assert m.group(1).strip() == "photo.png"

    def test_embed_with_dimension_display(self) -> None:
        m = self._RE.search("![[photo.png|200x150]]")
        assert m is not None
        assert m.group(1).strip() == "photo.png"
        assert m.group(2).strip() == "200x150"

    def test_embed_with_escaped_pipe_in_target(self) -> None:
        """Backslash-escaped pipe before the separator is treated as the
        separator itself (``\\|`` → literal ``|`` in display).  The target
        stops before the escaped pipe."""
        m = self._RE.search(r"![[target\|display]]")
        assert m is not None
        assert m.group(1).strip() == "target"
        assert m.group(2).strip() == "display"

    def test_non_embed_wiki_link_not_matched(self) -> None:
        """``[[link]]`` without ``!`` is NOT matched."""
        assert self._RE.search("[[plain link]]") is None
        assert self._RE.search("[[link|text]]") is None

    def test_markdown_image_syntax_not_matched(self) -> None:
        """Standard ``![alt](url)`` is NOT matched by the wiki pattern."""
        assert self._RE.search("![alt](img.png)") is None


class TestWikiEmbedSizePattern:
    """Verify that ``WIKI_EMBED_SIZE_PATTERN`` matches wiki embeds with
    explicit pixel dimensions."""

    _RE = re.compile(WIKI_EMBED_SIZE_PATTERN)

    def test_width_and_height(self) -> None:
        m = self._RE.search("![[img.png|200x150]]")
        assert m is not None
        assert m.group(1).strip() == "img.png"
        assert m.group(2) == "200"
        assert m.group(3) == "150"

    def test_width_only(self) -> None:
        m = self._RE.search("![[img.png|200]]")
        assert m is not None
        assert m.group(1).strip() == "img.png"
        assert m.group(2) == "200"
        assert m.group(3) is None

    def test_width_with_trailing_x_not_matched(self) -> None:
        """``x`` without trailing digits is not matched — the pattern requires
        at least one digit after ``x``."""
        assert self._RE.search("![[img.png|200x]]") is None

    def test_embed_without_dimensions_not_matched(self) -> None:
        """A plain embed without dimensions is NOT matched by the size pattern."""
        assert self._RE.search("![[file.md]]") is None
        assert self._RE.search("![[file.md|text]]") is None

    def test_non_embed_not_matched(self) -> None:
        assert self._RE.search("[[img.png|200x150]]") is None
