"""Tests for scheme-derived, cross-level heading cleanup recognition."""

from __future__ import annotations

import pytest

from docwen_core.text.heading_numbering import (
    _STYLE_CONVERTERS,
    _STYLE_MATCH_PATTERNS,
    DEFAULT_HANDWRITTEN_NUMBER_RULES,
    HeadingFormatter,
    compile_clean_rules_from_data,
    compile_scheme_cleanup_rules,
    heading_template_has_cleanup_boundary,
    strip_heading_prefix,
)

pytestmark = pytest.mark.unit


def test_scheme_recognizers_cover_every_builtin_formatter_style() -> None:
    assert set(_STYLE_MATCH_PATTERNS) == set(_STYLE_CONVERTERS)

    for style, converter in _STYLE_CONVERTERS.items():
        rules = compile_scheme_cleanup_rules({"custom": {"enabled": True, "level_1": {"format": f"{{1.{style}}}. "}}})
        for value in (1, 9, 10, 27, 50, 51, 99, 100, 3999, 4000):
            prefix = f"{converter(value)}. "
            assert strip_heading_prefix(prefix + "Title", rules=rules) == (prefix, "Title"), (
                style,
                value,
                prefix,
            )


def test_scheme_circled_style_matches_only_formatter_output() -> None:
    rules = compile_scheme_cleanup_rules({"custom": {"enabled": True, "level_1": {"format": "{1.arabic_circled} "}}})

    assert strip_heading_prefix("① Title", rules=rules) == ("① ", "Title")
    assert strip_heading_prefix("(51) Title", rules=rules) == ("(51) ", "Title")
    for unrelated in ("❶ Title", "⓵ Title", "㈠ Title", "㉠ Title", "㊥ Title"):
        assert strip_heading_prefix(unrelated, rules=rules) == ("", unrelated)


@pytest.mark.parametrize(
    ("style", "accepted", "unrelated"),
    [
        ("chinese_lower", ("九十九", "100"), ("1", "99", "0100")),
        ("chinese_upper", ("玖拾玖", "100"), ("1", "99", "0100")),
        ("roman_lower", ("mmmcmxcix", "4000"), ("1", "3999", "04000")),
        ("roman_upper", ("MMMCMXCIX", "4000"), ("1", "3999", "04000")),
        ("arabic_circled", ("㊿", "(51)"), ("(1)", "(50)", "(051)")),
    ],
)
def test_numeric_fallbacks_start_only_where_the_formatter_uses_them(style, accepted, unrelated) -> None:
    rules = compile_scheme_cleanup_rules({"custom": {"enabled": True, "level_1": {"format": f"{{1.{style}}} "}}})

    for label in accepted:
        assert strip_heading_prefix(f"{label} Title", rules=rules) == (f"{label} ", "Title")
    for label in unrelated:
        heading = f"{label} Title"
        assert strip_heading_prefix(heading, rules=rules) == ("", heading)


@pytest.mark.parametrize(
    ("style", "headings"),
    [
        ("roman_lower", ("civil. Rights", "iiii. Title", "ic. Title")),
        ("roman_upper", ("CIVIL. Rights", "IIII. Title", "IC. Title")),
        ("chinese_lower", ("一一. 普通文字", "十十. 普通文字", "一十. 手写编号")),
        ("chinese_upper", ("壹壹. 普通文字", "拾拾. 普通文字", "壹拾. 手写编号")),
        ("arabic_half", ("01. Identifier", "0. Identifier")),
        ("arabic_full", ("０１. Identifier", "０. Identifier")),
    ],
)
def test_scheme_recognizers_preserve_text_that_the_formatter_cannot_emit(style, headings) -> None:
    rules = compile_scheme_cleanup_rules({"custom": {"enabled": True, "level_1": {"format": f"{{1.{style}}}. "}}})

    for heading in headings:
        assert strip_heading_prefix(heading, rules=rules) == ("", heading)


def test_roman_placeholder_cannot_disappear_before_a_roman_literal_suffix() -> None:
    rules = compile_scheme_cleanup_rules({"custom": {"enabled": True, "level_1": {"format": "{1.roman_lower}civil. "}}})

    assert strip_heading_prefix("civil. Rights", rules=rules) == ("", "civil. Rights")
    assert strip_heading_prefix("icivil. Rights", rules=rules) == ("icivil. ", "Rights")


@pytest.mark.parametrize("style", ["roman_lower", "roman_upper"])
def test_canonical_roman_recognizers_cover_all_formatter_values(style) -> None:
    rules = compile_scheme_cleanup_rules({"custom": {"enabled": True, "level_1": {"format": f"{{1.{style}}}. "}}})
    for value in range(1, 4000):
        prefix = _STYLE_CONVERTERS[style](value) + ". "
        assert strip_heading_prefix(prefix + "Title", rules=rules) == (prefix, "Title")


def test_skipped_parent_counters_are_positive_while_literal_zero_is_preserved() -> None:
    scheme = {"enabled": True, "level_3": {"format": "0.{1.arabic_half}.{2.arabic_half}.{3.arabic_half} "}}
    formatter = HeadingFormatter(scheme)
    rules = compile_scheme_cleanup_rules({"custom": scheme})

    for _ in range(2):
        rendered = formatter.format_heading("Skipped parents", 3)
        assert rendered == "0.1.1.1 Skipped parents"
        assert strip_heading_prefix(rendered, rules=rules) == ("0.1.1.1 ", "Skipped parents")
        formatter.reset_counters()


def test_cross_level_scheme_matching_ignores_locale_and_excludes_disabled_schemes() -> None:
    rules = compile_scheme_cleanup_rules(
        {
            "localized": {
                "enabled": True,
                "locales": ["zh_CN"],
                "level_2": {"format": "（{2.chinese_lower}）"},
            },
            "disabled": {"enabled": False, "level_1": {"format": "OFF: {1.arabic_half} "}},
        },
        ["localized", "disabled"],
    )

    assert strip_heading_prefix("（一）Title", rules=rules) == ("（一）", "Title")
    assert strip_heading_prefix("OFF: 3 Title", rules=rules) == ("", "OFF: 3 Title")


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
    rules = compile_scheme_cleanup_rules({"hierarchical": {"enabled": True, "level_1": {"format": "{1.arabic_half} "}}})

    assert strip_heading_prefix("1 Introduction", rules=rules) == ("1 ", "Introduction")


def test_handwritten_circled_rule_does_not_match_kana() -> None:
    rules = compile_clean_rules_from_data(DEFAULT_HANDWRITTEN_NUMBER_RULES)

    assert strip_heading_prefix("❶ Manual title", rules=rules) == ("❶", " Manual title")
    assert strip_heading_prefix("テストタイトル", rules=rules) == ("", "テストタイトル")


@pytest.mark.parametrize(
    ("template", "unmarked_prefix"),
    [
        ("Notice: ", None),
        ("{1.letter_upper}", None),
        ("{1.letter_upper} ", None),
        ("{1.arabic_half}{2.arabic_half} ", None),
        ("条款{{1.arabic_half}} ", "条款{1} "),
        ("Q{1.arabic_half}) ", "Q1) "),
        ("{1.arabic_half}.{2.arabic_half}. ", "1.1. "),
        ("{1.letter_upper}.&nbsp;", "A.\u00a0"),
        ("第{1.chinese_lower}章　", "第一章　"),
    ],
)
def test_custom_formats_only_remove_unmarked_labels_with_a_clear_boundary(template, unmarked_prefix) -> None:
    scheme = {"enabled": True, "level_1": {"format": template}}
    rules = compile_scheme_cleanup_rules({"custom": scheme})
    title = "API 设计"
    rendered = HeadingFormatter(scheme).format_heading(title, 1)

    assert heading_template_has_cleanup_boundary(template) is (unmarked_prefix is not None)
    if unmarked_prefix is None:
        assert strip_heading_prefix(rendered, rules=rules) == ("", rendered)
    else:
        assert rendered == unmarked_prefix + title
        assert strip_heading_prefix(rendered, rules=rules) == (unmarked_prefix, title)

    marked = HeadingFormatter(scheme, mark_generated_numbers=True).format_heading(title, 1)
    assert strip_heading_prefix(marked, rules=rules)[1] == title


def test_fixed_text_is_excluded_without_disabling_the_rest_of_the_scheme() -> None:
    scheme = {"enabled": True, "level_1": {"format": "注意："}, "level_2": {"format": "（{2.arabic_half}）"}}
    rules = compile_scheme_cleanup_rules({"custom": scheme})

    assert strip_heading_prefix("注意：保留原文", rules=rules) == ("", "注意：保留原文")
    assert strip_heading_prefix("（2）保留原文", rules=rules) == ("（2）", "保留原文")


def test_a_short_pattern_cannot_eat_the_start_of_a_decimal_or_initialism() -> None:
    scheme = {"level_1": {"format": "{1.arabic_half}."}, "level_2": {"format": "{2.letter_upper}."}}
    rules = compile_scheme_cleanup_rules({"custom": scheme})

    for heading in ("1.2 Release Notes", "U.S. Policy", "1.", "U. "):
        assert strip_heading_prefix(heading, rules=rules) == ("", heading)
    assert strip_heading_prefix("U. Ordinary title", rules=rules) == ("U.", " Ordinary title")
