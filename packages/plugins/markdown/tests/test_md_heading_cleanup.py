"""Default scheme-derived heading cleanup at the real Markdown processor boundary."""

import tomllib
from pathlib import Path

import pytest
from tests.support.numbering import repository_numbering_snapshot

from docwen_plugin_markdown.numbering.converter import MdNumberingProcessor
from docwen_runtime.config import build_heading_cleanup_rules

from .conftest import make_context, write_temp_md

_snapshot = repository_numbering_snapshot()
_snapshot["numbering"]["cleanup"] = tomllib.loads(
    (Path(__file__).resolve().parents[4] / "configs/numbering/cleanup.toml").read_text(encoding="utf-8")
)
_DEFAULT_CLEANUP_RULES = build_heading_cleanup_rules(_snapshot)


@pytest.mark.contract
def test_default_cleanup_distinguishes_exact_scheme_from_handwritten_spacing():
    md_path = write_temp_md("## 第一条 手写条文\n\n## 第一条\u3000方案条文\n")
    ctx, _workspace = make_context(
        md_path,
        target_format="md",
        action_name="process_md_numbering",
        options={"remove_numbering": True, "add_numbering": False},
        heading_cleanup_rules=_DEFAULT_CLEANUP_RULES,
    )

    result = MdNumberingProcessor().convert(ctx)

    assert result.success
    assert Path(result.artifacts[0].staging_path).read_text(encoding="utf-8") == ("## 第一条 手写条文\n\n## 方案条文\n")
