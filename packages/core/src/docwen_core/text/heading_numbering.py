"""Heading numbering — detection, stripping, and formatting.

This module is the **single source of truth** for heading numbering
detection, stripping, and formatting within the docwen project.

It has **zero dependencies** on any plugin (document, markdown, gongwen)
or on docwen-runtime.  The only intra-project import allowed is
``docwen_core.text.numbering``.

Typical usage::

    from docwen_core.text.heading_numbering import (
        compile_clean_rules_from_data,
        detect_heading_prefix,
        strip_heading_prefix,
        HeadingFormatter,
    )

    rules = compile_clean_rules_from_data(
        [
            {"id": "chapter", "pattern": r"^第一章　", "level": 1},
            {"id": "section", "pattern": r"^（一）", "level": 2},
        ]
    )

    # Detect / strip a heading prefix with request-owned rules
    info = detect_heading_prefix("第一章　总则", rules=rules)
    assert info.rule_id == "legal_unit"
    assert info.prefix == "第一章　"
    assert info.clean_text == "总则"

    prefix, clean = strip_heading_prefix("（一）背景", rules=rules)
    assert prefix == "（一）"

    # Apply a numbering scheme
    config = {"level_1": {"format": "{1.chinese_lower}、"}}
    fmt = HeadingFormatter(config)
    result = fmt.format_heading("概述", 1)   # → "一、概述"
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from docwen_core.text.numbering import (
    number_to_arabic_full,
    number_to_chinese,
    number_to_chinese_upper,
    number_to_circled,
    number_to_letter_lower,
    number_to_letter_upper,
    number_to_roman_lower,
    number_to_roman_upper,
)

# ═══════════════════════════════════════════════════════════════════════════
# HeadingPrefixInfo
# ═══════════════════════════════════════════════════════════════════════════


@dataclass(frozen=True)
class HeadingPrefixInfo:
    """Describes a detected heading-numbering prefix.

    Attributes:
        prefix: The matched prefix text as it appears in the source
            (e.g. ``"一、"``, ``"（1）"``, ``"1.1 "``).
        clean_text: The remainder of the input after removing the prefix.
        numbering_level: Implied heading level (1–9), or ``0`` when no
            prefix was detected.
        rule_id: Identifier of the rule that matched
            (e.g. ``"chinese_顿号"``, ``"circled"``, ``"hierarchical"``).
    """

    prefix: str
    clean_text: str
    numbering_level: int
    rule_id: str


class NumberingSchemeResolutionError(ValueError):
    """Typed failure raised when an explicitly requested scheme is unusable."""

    def __init__(
        self,
        *,
        error_type: str,
        diagnostic_code: str,
        message: str,
    ) -> None:
        super().__init__(message)
        self.error_type = error_type
        self.diagnostic_code = diagnostic_code


# ═══════════════════════════════════════════════════════════════════════════
# Strip rules — immutable request data (longest match wins; order breaks ties)
# ═══════════════════════════════════════════════════════════════════════════

HeadingCleanupRule = tuple[str, re.Pattern[str], int]
HeadingCleanupRules = tuple[HeadingCleanupRule, ...]


def compile_clean_rules_from_data(
    rules_data: Sequence[Mapping[str, Any]],
) -> HeadingCleanupRules:
    """Compile immutable handwritten-number rules from ordered data."""
    compiled: list[HeadingCleanupRule] = []
    for rule in rules_data:
        if not rule.get("enabled", True):
            continue
        rule_id = str(rule.get("id", ""))
        pattern_str = str(rule.get("pattern", ""))
        level = int(rule.get("level", 0))
        try:
            compiled_pattern = re.compile(pattern_str)
        except re.error:
            continue
        compiled.append((rule_id, compiled_pattern, level))
    return tuple(compiled)


# Each branch requires a nonempty highest Roman place. An all-optional Roman
# grammar can otherwise match an empty counter before a literal Roman suffix.
_ROMAN_COUNTER_PATTERN = (
    r"(?:m{1,3}(?:cm|cd|d?c{0,3})(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})"
    r"|(?:cm|cd|dc{0,3}|c{1,3})(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})"
    r"|(?:xc|xl|lx{0,3}|x{1,3})(?:ix|iv|v?i{0,3})"
    r"|ix|iv|vi{0,3}|i{1,3})"
)

_STYLE_MATCH_PATTERNS: dict[str, str] = {
    # These patterns mirror positive-counter output from _STYLE_CONVERTERS.
    # Only positive counter values actually emitted as digits are fallbacks:
    # Chinese >= 100, Roman >= 4000, circled >= 51. Otherwise a Chinese
    # level can steal an Arabic level with the same surrounding punctuation.
    "arabic_circled": r"(?:[①-⑳㉑-㉟㊱-㊿]|\((?:5[1-9]|[6-9][0-9]|[1-9][0-9]{2,})\))",
    "arabic_full": r"[１-９][０-９]*",
    "arabic_half": r"[1-9][0-9]*",
    "chinese_lower": r"(?:[二三四五六七八九]?十[一二三四五六七八九]?|[一二三四五六七八九]|[1-9][0-9]{2,})",
    "chinese_upper": r"(?:[贰叁肆伍陆柒捌玖]?拾[壹贰叁肆伍陆柒捌玖]?|[壹贰叁肆伍陆柒捌玖]|[1-9][0-9]{2,})",
    "letter_lower": r"[a-z]+",
    "letter_upper": r"[A-Z]+",
    "roman_lower": rf"(?:{_ROMAN_COUNTER_PATTERN}|[4-9][0-9]{{3}}|[1-9][0-9]{{4,}})",
    "roman_upper": rf"(?:{_ROMAN_COUNTER_PATTERN.upper()}|[4-9][0-9]{{3}}|[1-9][0-9]{{4,}})",
}


def _scheme_template_pattern(template: str) -> re.Pattern[str] | None:
    """Compile a supported scheme template into an anchored prefix recognizer."""
    normalized = template.replace("&nbsp;", "\u00a0")
    pieces: list[str] = []
    cursor = 0
    for match in _PLACEHOLDER_RE.finditer(normalized):
        literal = normalized[cursor : match.start()]
        if "{" in literal or "}" in literal:
            return None
        style_pattern = _STYLE_MATCH_PATTERNS.get(match.group(2))
        if style_pattern is None:
            return None
        pieces.append(re.escape(literal))
        pieces.append(style_pattern)
        cursor = match.end()
    tail = normalized[cursor:]
    if "{" in tail or "}" in tail:
        return None
    pieces.append(re.escape(tail))
    try:
        return re.compile("^" + "".join(pieces))
    except re.error:
        return None


def compile_scheme_cleanup_rules(
    schemes: Mapping[str, Any],
    order: Sequence[str] = (),
) -> HeadingCleanupRules:
    """Compile cross-level recognizers from every enabled numbering scheme.

    Recognition ignores UI locale and the selected generation scheme. A
    prefix may have been generated by any enabled scheme and may now appear
    at a different Markdown or Word heading level.
    """
    ordered_ids = [str(item) for item in order]
    ordered_ids.extend(str(item) for item in schemes if str(item) not in ordered_ids)
    compiled: list[HeadingCleanupRule] = []
    for scheme_id in ordered_ids:
        raw_scheme = schemes.get(scheme_id)
        if not isinstance(raw_scheme, Mapping) or raw_scheme.get("enabled", True) is not True:
            continue
        for level in range(1, 10):
            raw_level = raw_scheme.get(f"level_{level}")
            if not isinstance(raw_level, Mapping):
                continue
            template = raw_level.get("format")
            if not isinstance(template, str) or not template:
                continue
            pattern = _scheme_template_pattern(template)
            if pattern is not None:
                compiled.append((f"scheme:{scheme_id}:level_{level}", pattern, level))
    return tuple(compiled)


DEFAULT_HANDWRITTEN_NUMBER_RULES: tuple[dict[str, Any], ...] = (
    {
        "id": "handwritten_legal_unit",
        "enabled": True,
        "pattern": r"^[\s ]*第[\s ]*[一二三四五六七八九十百千万\d]+[\s ]*[编章节条回][\s ]+",
        "level": 1,
    },
    {
        "id": "handwritten_chinese_separator",
        "enabled": True,
        "pattern": r"^[一二三四五六七八九十百千万]+、",
        "level": 1,
    },
    {
        "id": "handwritten_chinese_bracket",
        "enabled": True,
        "pattern": r"^[（(][一二三四五六七八九十百千万]+[)）]",
        "level": 2,
    },
    {
        "id": "handwritten_arabic_separator",
        "enabled": True,
        "pattern": r"^[0-9０-９]+[.．、，,。](?![0-9０-９])",
        "level": 3,
    },
    {
        "id": "handwritten_arabic_space",
        "enabled": True,
        "pattern": r"^[0-9０-９]+[\s\u3000]+",
        "level": 3,
    },
    {
        "id": "handwritten_arabic_bracket",
        "enabled": True,
        "pattern": r"^[（(][0-9０-９]+[)）]",
        "level": 4,
    },
    {
        "id": "handwritten_circled",
        "enabled": True,
        "pattern": r"^[\u2460-\u249B\u24EA-\u24FF\u2776-\u2793\u3220-\u3229\u3251-\u325F\u3280-\u3289\u32B1-\u32BF]",
        "level": 5,
    },
    {
        "id": "handwritten_hierarchical",
        "enabled": True,
        "pattern": r"^[0-9０-９]+(?:[.．][0-9０-９]+)+[.．\s ]*",
        "level": 3,
    },
    {
        "id": "handwritten_chinese_unit",
        "enabled": True,
        "pattern": r"^[\s\u3000]*[卷篇册部集期编章节回][\s]*[一二三四五六七八九十百千万\d]+[\s]+",
        "level": 1,
    },
    {
        "id": "handwritten_legal_english",
        "enabled": True,
        "pattern": r"^[\s]*(?:Chapter|Part|Volume|Book|Section)\s+[0-9IVXLCDMivxlcdm]+[\s.:-]+",
        "level": 1,
    },
    {
        "id": "handwritten_letter",
        "enabled": True,
        "pattern": r"^[A-Z]+[.)]\s*",
        "level": 3,
    },
)


# ═══════════════════════════════════════════════════════════════════════════
# Public detection / stripping API
# ═══════════════════════════════════════════════════════════════════════════


WORD_JOINER = "\u2060"
_MARKED_NUMBER_SEPARATORS = " \t\u00a0\u3000"


def _is_calendar_year_prefix(prefix: str, clean_text: str) -> bool:
    """Keep year-led titles such as 2026 年发展规划 intact.

    Both scheme-derived and handwritten number-plus-space patterns can match
    a year. A following Chinese year unit makes that token content, not a
    removable heading label.
    """
    if re.fullmatch(r"[0-9０-９]+[ \t\u00a0\u3000]+", prefix) is None:
        return False
    remainder = clean_text.lstrip(_MARKED_NUMBER_SEPARATORS)
    return remainder.startswith(("年", "年度", "年份", "年间", "年内", "年初", "年末", "年终"))


def has_incomplete_numbering_marker(text: str) -> bool:
    """Match Number Suite's one-sided-marker protection, even inside a title."""
    first = text.find(WORD_JOINER)
    return first >= 0 and text.find(WORD_JOINER, first + 1) < 0


def marked_heading_prefix(text: str) -> HeadingPrefixInfo | None:
    """Read Number Suite's leading paired U+2060 provenance marker.

    Accepts a nonblank, single-line label, optional spaces or tabs (including
    the no-break and ideographic spaces used by schemes), and a meaningful title.
    A marker is provenance, not a restriction to a particular number alphabet.
    """
    if not text.startswith(WORD_JOINER):
        return None
    closing = text.find(WORD_JOINER, 1)
    if closing < 0:
        return None
    label = text[1:closing]
    if not label.strip() or "\n" in label or "\r" in label:
        return None
    end = closing + 1
    while end < len(text) and text[end] in _MARKED_NUMBER_SEPARATORS:
        end += 1
    if not text[end:].strip():
        return None
    return HeadingPrefixInfo(text[:end], text[end:], 0, "plugin-marker")


def wrap_generated_heading_number(prefix: str) -> str:
    """Wrap the complete generated label, leaving its separator unchanged."""
    label = prefix.rstrip(_MARKED_NUMBER_SEPARATORS)
    if not label.strip() or WORD_JOINER in prefix or "\n" in prefix or "\r" in prefix:
        return prefix
    return WORD_JOINER + label + WORD_JOINER + prefix[len(label) :]


def detect_heading_prefix(
    text: str,
    *,
    rules: Sequence[HeadingCleanupRule],
) -> HeadingPrefixInfo | None:
    """Detect a heading-numbering prefix in *text*.

    Recognizes a safe provenance marker first, then evaluates all request-owned
    rules. The longest valid prefix wins; rule order breaks equal-length ties.
    One-sided markers protect the original text.

    Args:
        text: The heading text to inspect.
        rules: Immutable rules compiled from the active request snapshot.

    Returns:
        A :class:`HeadingPrefixInfo` describing the match, or ``None``
        when no rule matches.
    """
    marked = marked_heading_prefix(text)
    if marked is not None:
        return marked
    if has_incomplete_numbering_marker(text):
        return None
    best: HeadingPrefixInfo | None = None
    for rule_id, pattern, level in rules:
        match = pattern.match(text)
        if match is None:
            continue
        prefix = match.group(0)
        clean_text = text[match.end() :]
        if _is_calendar_year_prefix(prefix, clean_text):
            continue
        candidate = HeadingPrefixInfo(
            prefix=prefix,
            clean_text=clean_text,
            numbering_level=level,
            rule_id=rule_id,
        )
        if best is None or len(candidate.prefix) > len(best.prefix):
            best = candidate
    return best


def strip_heading_prefix(
    text: str,
    *,
    rules: Sequence[HeadingCleanupRule],
) -> tuple[str, str]:
    """Convenience wrapper around :func:`detect_heading_prefix`.

    Returns a ``(prefix, clean_text)`` pair.  When no prefix is detected,
    returns ``("", text)``.

    Args:
        text: The heading text to strip.
        rules: Immutable rules compiled from the active request snapshot.

    Returns:
        A two-tuple ``(prefix, clean_text)``.
    """
    info = detect_heading_prefix(text, rules=rules)
    if info is None:
        return ("", text)
    return (info.prefix, info.clean_text)


# ═══════════════════════════════════════════════════════════════════════════
# Style converters  (same mapping as the original formatter)
# ═══════════════════════════════════════════════════════════════════════════

_STYLE_CONVERTERS: dict[str, Any] = {
    "chinese_lower": number_to_chinese,
    "chinese_upper": number_to_chinese_upper,
    "arabic_half": str,
    "arabic_full": number_to_arabic_full,
    "arabic_circled": number_to_circled,
    "letter_upper": number_to_letter_upper,
    "letter_lower": number_to_letter_lower,
    "roman_upper": number_to_roman_upper,
    "roman_lower": number_to_roman_lower,
}

_PLACEHOLDER_RE = re.compile(r"\{(\d+)\.(\w+)\}")


# ═══════════════════════════════════════════════════════════════════════════
# HeadingFormatter  (migrated from docwen_plugin_markdown.numbering_formatter)
# ═══════════════════════════════════════════════════════════════════════════


class HeadingFormatter:
    """Stateful formatter that applies a TOML numbering scheme to headings.

    Maintains per-level counters (1–9) that auto-increment on each call
    to :meth:`format_heading` and reset deeper levels when a shallower
    level is incremented.

    Usage::

        config = {"level_1": {"format": "第{1.chinese_lower}章　"}, ...}
        f = HeadingFormatter(config)
        prefix = f.format_heading("概述", 1)  # → "第一章　概述"
    """

    def __init__(
        self,
        scheme_config: dict[str, Any],
        max_level: int = 9,
        *,
        mark_generated_numbers: bool = False,
    ) -> None:
        """Initialise with a numbering scheme's level config dict.

        Args:
            scheme_config: Dict like ``{"level_1": {"format": "..."},
                "level_2": {"format": "..."}, ...}``.
            max_level: Maximum heading level (default 9).
            mark_generated_numbers: Wrap new labels in paired U+2060 markers.
        """
        self._counters = [0] * max_level
        self._mark_generated_numbers = mark_generated_numbers
        self._templates: dict[int, str] = {}

        for key, value in scheme_config.items():
            if key.startswith("level_"):
                try:
                    lvl = int(key.split("_", 1)[1])
                except (ValueError, IndexError):
                    continue
                if isinstance(value, dict):
                    self._templates[lvl] = value.get("format", "")

    def format_heading(self, text: str, level: int) -> str:
        """Increment counter for *level*, reset deeper levels, return prefixed text.

        Args:
            text: The raw heading text (without any existing numbering).
            level: The heading level (1‑based).

        Returns:
            The heading text with the numbering prefix prepended, or
            *text* unchanged if no template is defined for this level.
        """
        # Increment counter and reset deeper levels
        idx = level - 1
        if 0 <= idx < len(self._counters):
            self._counters[idx] += 1
            for i in range(idx + 1, len(self._counters)):
                self._counters[i] = 0

        # Existing provenance or a one-sided marker must never be doubled.
        # Counters still advance so subsequent headings keep their positions.
        if marked_heading_prefix(text) is not None or has_incomplete_numbering_marker(text):
            return text

        # Fetch template for this level
        template = self._templates.get(level, "")
        if not template:
            return text

        # Resolve placeholders
        prefix = self._resolve_template(template)
        prefix = prefix.replace("&nbsp;", "\u00a0")

        if self._mark_generated_numbers and text.strip():
            prefix = wrap_generated_heading_number(prefix)
        return prefix + text

    def _resolve_template(self, template: str) -> str:
        """Replace ``{级别.样式}`` placeholders with actual counter values.

        Args:
            template: Format string like ``"{1.chinese_lower}、"``.

        Returns:
            Resolved string like ``"一、"``.
        """

        def _replacer(m: re.Match) -> str:
            ref_level = int(m.group(1))
            style = m.group(2)

            if not (1 <= ref_level <= len(self._counters)):
                return str(ref_level)

            counter_value = self._counters[ref_level - 1]
            if counter_value == 0:
                counter_value = 1

            converter = _STYLE_CONVERTERS.get(style)
            if converter is None:
                return str(counter_value)

            try:
                return str(converter(counter_value))
            except Exception:
                return str(counter_value)

        return _PLACEHOLDER_RE.sub(_replacer, template)

    def reset_counters(self) -> None:
        """Reset all counters to zero."""
        self._counters = [0] * len(self._counters)


def resolve_heading_numbering_scheme(
    scheme_id: object,
    registry: Any,
) -> dict[str, dict[str, str]]:
    """Resolve one exact, enabled numbering scheme into formatter config.

    The caller decides whether numbering is requested.  Once requested, this
    function never selects a default and never treats an unusable scheme as a
    successful no-op.  ``registry`` is intentionally duck-typed so Core stays
    independent of the Runtime registry implementation.
    """

    requested = scheme_id.strip() if isinstance(scheme_id, str) else ""
    if not requested:
        raise NumberingSchemeResolutionError(
            error_type="invalid_input",
            diagnostic_code="NUMBERING-SCHEME-REQUIRED",
            message="add_numbering requires a non-empty numbering_scheme",
        )
    if registry is None:
        raise NumberingSchemeResolutionError(
            error_type="capability_unavailable",
            diagnostic_code="NUMBERING-REGISTRY-UNAVAILABLE",
            message=f"Numbering registry is unavailable for scheme '{requested}'",
        )

    try:
        scheme = registry.get_scheme(requested)
    except LookupError as exc:
        raise NumberingSchemeResolutionError(
            error_type="resource_not_found",
            diagnostic_code="NUMBERING-SCHEME-NOT-FOUND",
            message=f"Numbering scheme '{requested}' was not found",
        ) from exc

    if not bool(getattr(scheme, "enabled", True)):
        raise NumberingSchemeResolutionError(
            error_type="capability_unavailable",
            diagnostic_code="NUMBERING-SCHEME-DISABLED",
            message=f"Numbering scheme '{requested}' is disabled",
        )

    levels = getattr(scheme, "levels", None)
    scheme_config: dict[str, dict[str, str]] = {}
    if isinstance(levels, Mapping):
        for key, value in levels.items():
            level_key = str(key)
            format_text = str(value)
            if level_key.startswith("level_") and format_text:
                scheme_config[level_key] = {"format": format_text}
    if not scheme_config:
        raise NumberingSchemeResolutionError(
            error_type="invalid_input",
            diagnostic_code="NUMBERING-SCHEME-NO-LEVELS",
            message=f"Numbering scheme '{requested}' has no usable heading levels",
        )
    return scheme_config
