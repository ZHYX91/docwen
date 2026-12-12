"""Source instrumentation leaves the selected Mistune dialect and token order intact."""

from hashlib import sha256

import pytest

from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.models.semantic_document import SemanticMarkdownSource
from docwen_plugin_markdown.mistune_extensions import parse_markdown_text

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    "body",
    [
        "-\n- a\n\n- b\n  - c\n\n  d\n\n---\n",
        "> > x\n> > y\n>\n> z\n\n> a\nb\n",
        "> - first\n>   second\n> - third\n# end",
        "- [x] task\n- [ ] second\n\n    continued",
        "> [!NOTE] Same\n> Same\n\n> [!NOTE]\n> Same",
        "1.\tline\n\tline\n2. final",
        "| a | b |\n|---|---|\n|y|z|\n",
        "abc\n===\n\n***strong*** __italics__ ~~delete~~\n",
        "😀 中\r\n**same**\r\n> 中文\r\n\r\n# t",
        "first\rsecond\rlast",
        "### <u>styled</u> and a\\*b and __same__",
    ],
)
def test_projected_parser_leaves_the_dialect_unchanged(body):
    projection = MarkdownProjection(body, "source", sha256(body.encode()).hexdigest())
    ast = parse_markdown_text(body, projection=projection)
    plain = parse_markdown_text(body)

    def clean(nodes):
        for node in nodes:
            origin = node.pop("_markdown_source", None)
            node.pop("_text_projection", None)
            if node["type"] == "text" and node.get("raw"):
                assert isinstance(origin, SemanticMarkdownSource), node
                assert origin.start < origin.end <= len(body)
                text = body[origin.start : origin.end]
                assert text == node["raw"] or text.replace("\\*", "*") == node["raw"]
            clean(node.get("children", []))

    clean(ast)
    assert ast == plain
