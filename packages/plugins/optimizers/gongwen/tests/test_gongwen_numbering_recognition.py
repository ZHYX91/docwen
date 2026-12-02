"""Scheme-derived numbering inference through saved DOCX input."""

import pytest

pytestmark = pytest.mark.contract


def test_gongwen_numbering_infers_all_five_levels_without_trusting_word_styles(
    tmp_path,
):
    from docx import Document

    from docwen_core.text.heading_numbering import compile_scheme_cleanup_rules
    from docwen_plugin_optimizer_gongwen.extraction.paragraph_reader import read_paragraphs

    rules = compile_scheme_cleanup_rules(
        {
            "gongwen_standard": {
                "enabled": True,
                "level_1": {"format": "{1.chinese_lower}、"},
                "level_2": {"format": "（{2.chinese_lower}）"},
                "level_3": {"format": "{3.arabic_half}. "},
                "level_4": {"format": "（{4.arabic_half}）"},
                "level_5": {"format": "{5.arabic_circled} "},
            }
        }
    )
    document = Document()
    document.add_paragraph("一、总体要求", style="Normal")
    document.add_paragraph("（一）指导思想", style="Heading 1")
    document.add_paragraph("1. 工作目标", style="Heading 5")
    document.add_paragraph("（1）具体措施", style="Normal")
    document.add_paragraph("① 具体事项", style="Heading 2")
    source = tmp_path / "gongwen-number-levels.docx"
    document.save(source)

    features = read_paragraphs(Document(source), cleanup_rules=rules)

    assert [(item.text, item.heading_level) for item in features] == [
        ("总体要求", 1),
        ("指导思想", 2),
        ("工作目标", 3),
        ("具体措施", 4),
        ("具体事项", 5),
    ]


def test_gongwen_scheme_numbering_does_not_promote_numbered_prose_to_a_heading(
    tmp_path,
):
    from docx import Document

    from docwen_core.text.heading_numbering import compile_scheme_cleanup_rules
    from docwen_plugin_optimizer_gongwen.extraction.paragraph_reader import read_paragraphs

    rules = compile_scheme_cleanup_rules(
        {"gongwen_standard": {"enabled": True, "level_3": {"format": "{3.arabic_half}. "}}}
    )
    document = Document()
    document.add_paragraph("1. 这是普通正文。", style="Normal")
    source = tmp_path / "numbered-prose.docx"
    document.save(source)

    feature = read_paragraphs(Document(source), cleanup_rules=rules)[0]

    assert feature.text == "这是普通正文。"
    assert feature.heading_level == 0
    assert feature.list_marker == "1. "
