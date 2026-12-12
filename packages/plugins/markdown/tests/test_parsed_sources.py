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
        "X[^a]\n\n[^a]: [go][l]\n\n[l]: #title",
        "a[^2] b[^1] c[^2]\n\n[^1]: [go][]\n[^2]: [go]\n\n[go]: #title",
        "a[^1]\n\n[^1]: first\n\n    > [go][l]\n\n[l]: #title",
        "a[^1]\r\n\r\n[^1]: first\r\n    - body\r\n    - [go]\r\n\r\n[go]: #target",
        "-\n  next",
        "1.\n   next\n2. ok",
        "- \n  - child\n- next",
        "+\t\r\n  line\r\n+\t\r\n  line",
        " *\n   😀\n * next",
        "2)\n   ![x](a.png)\n3)\n   after",
        "> -\n>   > quote\n> - next",
        "-\n\n- next\n-\n",
        "1.\n   -\n     inner\n2. last",
        "-\n\tpartially expanded tab\n- after",
        "-\n  -\n  - second\n- after",
        "-\n  next\n\n  continuation\n\n- end",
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


def test_marker_only_line_belongs_to_item_but_not_to_child_text_or_image():
    body = "1.\r\n   - \r\n     ![same](a.png)\r\n2.\r\n   same"
    projection = MarkdownProjection(body, "source", sha256(body.encode()).hexdigest(), base=17)
    [items] = parse_markdown_text(body, projection=projection)
    first, second = items["children"]
    [nested] = first["children"][0]["children"]
    [image] = nested["children"][0]["children"]
    [text] = second["children"][0]["children"]

    def extent(token):
        source = token["_markdown_source"]
        assert isinstance(source, SemanticMarkdownSource)
        return source.start - 17, source.end - 17

    assert extent(first) == (0, body.index("2."))
    assert extent(nested) == (body.index("-"), body.index("2."))
    assert extent(image) == (body.index("!"), body.index(")") + 1)
    assert extent(second) == (body.index("2."), len(body))
    assert extent(text) == (body.rindex("same"), len(body))


def test_marker_only_items_render_bound_image_and_following_text(tmp_path):
    from docx import Document
    from PIL import Image

    from .test_analysis_consumption import _convert, _template

    Image.new("RGB", (8, 7), "blue").save(tmp_path / "photo.png")
    body = "- \n  - ![demo](a.png)\n- \n  after"
    result = _convert(tmp_path, _template(), [body], [{"input_id": "photo.png"}])
    assert result.success, result.error
    reopened = Document(result.artifacts[0].staging_path)
    assert len(reopened.inline_shapes) == 1
    assert any("after" in paragraph.text for paragraph in reopened.paragraphs)
