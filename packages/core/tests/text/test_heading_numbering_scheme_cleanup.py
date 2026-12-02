"""Tests for scheme-derived, cross-level heading cleanup recognition."""

from __future__ import annotations

import pytest

from docwen_core.text.heading_numbering import (
    DEFAULT_HANDWRITTEN_NUMBER_RULES,
    _STYLE_CONVERTERS,
    _STYLE_MATCH_PATTERNS,
    compile_clean_rules_from_data,
    compile_scheme_cleanup_rules,
    strip_heading_prefix,
)


def test_scheme_recognizers_cover_every_builtin_formatter_style() -> None:
    assert set(_STYLE_MATCH_PATTERNS) == set(_STYLE_CONVERTERS)

    for style, converter in _STYLE_CONVERTERS.items():
        rules = compile_scheme_cleanup_rules(
            {"custom": {"enabled": True, "level_1": {"format": f"{{1.{style}}}. "}}}
        )
        for value in (1, 9, 10, 27, 50, 51, 99, 100, 3999, 4000):
            prefix = f"{converter(value)}. "
            assert strip_heading_prefix(prefix + "Title", rules=rules) == (prefix, "Title"), (
                style,
                value,
                prefix,
            )


def test_scheme_circled_style_matches_only_formatter_output() -> None:
    rules = compile_scheme_cleanup_rules(
        {"custom": {"enabled": True, "level_1": {"format": "{1.arabic_circled} "}}}
    )

    assert strip_heading_prefix("① Title", rules=rules) == ("① ", "Title")
    assert strip_heading_prefix("(51) Title", rules=rules) == ("(51) ", "Title")
    for unrelated in ("❶ Title", "⓵ Title", "㈠ Title"):
        assert strip_heading_prefix(unrelated, rules=rules) == ("", unrelated)


def test_cross_level_scheme_matching_ignores_locale_and_excludes_disabled_schemes(
) -> None:
    rules = compile_scheme_cleanup_rules(
        {
            "localized": {
                "enabled": True,
                "locales": ["zh_CN"],
                "level_2": {"format": "（{2.chinese_lower}）"},
            },
            "disabled": {"enabled": False, "level_1": {"format": "OFF: "}},
        },
        ["localized", "disabled"],
    )

    assert strip_heading_prefix("（一）Title", rules=rules) == ("（一）", "Title")
    assert strip_heading_prefix("OFF: Title", rules=rules) == ("", "OFF: Title")


def test_longest_overlapping_scheme_prefix_wins() -> None:
    rules = compile_scheme_cleanup_rules(
        {
            "short": {"enabled": True, "level_1": {"format": "{1.arabic_half}."}},
            "long": {"enabled": True, "level_2": {"format": "{1.arabic_half}.{2.arabic_half} "}},
        },
        ["short", "long"],
    )

    assert strip_heading_prefix("1.2 Title", rules=rules) == ("1.2 ", "Title")


@pytest.mark.parametrize(
    "heading",
    ("2026 年发展规划", "2026 年度工作", "２０２６ 年份说明", "v1.2 功能介绍", "テストタイトル"),
)
def test_ambiguous_years_and_non_numeric_titles_are_preserved(heading: str) -> None:
    scheme_rules = compile_scheme_cleanup_rules(
        {"hierarchical": {"enabled": True, "level_1": {"format": "{1.arabic_half} "}}}
    )
    handwritten_rules = compile_clean_rules_from_data(DEFAULT_HANDWRITTEN_NUMBER_RULES)
    rules = (*scheme_rules, *handwritten_rules)

    assert strip_heading_prefix(heading, rules=rules) == ("", heading)


def test_number_plus_space_still_matches_an_unambiguous_heading_label() -> None:
    rules = compile_scheme_cleanup_rules(
        {"hierarchical": {"enabled": True, "level_1": {"format": "{1.arabic_half} "}}}
    )

    assert strip_heading_prefix("1 Introduction", rules=rules) == ("1 ", "Introduction")


def test_handwritten_circled_rule_does_not_match_kana() -> None:
    rules = compile_clean_rules_from_data(DEFAULT_HANDWRITTEN_NUMBER_RULES)

    assert strip_heading_prefix("❶ Manual title", rules=rules) == ("❶", " Manual title")
    assert strip_heading_prefix("テストタイトル", rules=rules) == ("", "テストタイトル")
