"""Regression tests for recognition reassignment of required fields."""

import pytest

from docwen_plugin_optimizer_gongwen.models import (
    ParagraphFeature,
    RecognitionCandidate,
    RecognitionResult,
)
from docwen_plugin_optimizer_gongwen.recognition.reevaluation import maybe_reevaluate
from docwen_plugin_optimizer_gongwen.recognition.scorer import ElementScorer

pytestmark = pytest.mark.contract


@pytest.mark.parametrize("other_signature", [False, True], ids=["only-signature", "another-signature"])
def test_title_reassignment_must_reduce_missing_required_elements(other_signature: bool) -> None:
    features = [
        ParagraphFeature(index=0, text="关于xxx的通知", font_name="小标宋", font_size_pt=22.0),
        ParagraphFeature(index=1, text="国务院办公厅", font_name="仿宋"),
        ParagraphFeature(index=2, text="2024年1月15日"),
    ]
    candidates = {
        0: RecognitionCandidate(
            element_type="issuing_authority_mark" if other_signature else "issuing_authority_signature",
            score=60,
            para_index=0,
            confidence="low",
        ),
        2: RecognitionCandidate(
            element_type="issue_date",
            score=80,
            para_index=2,
            confidence="medium",
        ),
    }
    if other_signature:
        candidates[1] = RecognitionCandidate(
            element_type="issuing_authority_signature",
            score=50,
            para_index=1,
            confidence="low",
        )
    result = RecognitionResult(
        candidates=candidates,
        yaml_info={},
        skip_indices=[],
        review_signals=[],
        missing_required=[],
        validation_finding_count=0,
    )
    scorer = ElementScorer()
    scorer.reset_context(features)

    reevaluated = maybe_reevaluate(scorer, features, result)

    if other_signature:
        assert reevaluated.candidates[0].element_type == "title"
        assert reevaluated.candidates[1].element_type == "issuing_authority_signature"
        assert reevaluated.missing_required == []
        assert reevaluated.review_signals
    else:
        assert reevaluated.candidates[0].element_type == "issuing_authority_signature"
        assert reevaluated.missing_required == ["title"]
        assert reevaluated.review_signals == []
