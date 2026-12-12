"""Declared reference images reach the DOCX media part selected by each binding."""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any

import pytest
from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.ns import qn
from docx.shared import Inches
from PIL import Image
from tests.support.cancellation import FakeCancellationTokenView
from tests.support.config import FakeConfigView
from tests.support.execution import FakeExecutionContext
from tests.support.logging import FakePluginLogger
from tests.support.progress import FakeProgressSink
from tests.support.workspace import FakeWorkspaceHandle

from docwen_core.docx_parsing.image_extraction import extract_images_from_element
from docwen_core.docx_semantics_v3 import DocxSemanticsV3Error, DocxSemanticsV3Recovery, resource_less_image_marker
from docwen_core.links.declared_resources import DeclaredResourceError, DeclaredResourceResolver
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest, OutputPolicy
from docwen_plugin_markdown.mistune_extensions import create_extended_markdown
from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter
from docwen_runtime.config import build_document_style_catalog

pytestmark = pytest.mark.contract


@pytest.mark.parametrize(
    "token,definition",
    [
        ("![ref][image]", "[image]: active.png\n"),
        ("![image][]", "[image]: active.png\n"),
        ("![image]", "[image]: active.png\n"),
        ("![ref][IMAGE   NAME]", '[image\nname]:\n <active.png>\n "title"\n'),
        ("![ref][image]", '[image]: active.png "title\ncontinued"\n'),
        ("![ref][image]", "[image]: active.png\n[IMAGE]: ignored.png\n"),
        ("![image]", "[^note]: text\n[image]: active.png\n"),
        ("![image]", "[^note]:\n    body\n[image]: active.png\n"),
    ],
)
def test_reference_images_embed_the_authenticated_resources(
    token: str, definition: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = token + "\n\n![other](active.png)\n\n" + definition
    _assert_authenticated_images(source, token, tmp_path, monkeypatch)


@pytest.mark.parametrize(
    "source,token,alt",
    [
        ("> ![im\n> age]\n>\n> [im\n> age]: active.png\n", "![im\n> age]", "im\nage"),
        ("> ![ref][im\n> age]\n>\n> [im age]: active.png\n", "![ref][im\n> age]", "ref"),
        ("> ![im\n> age][]\n>\n> [im age]: active.png\n", "![im\n> age][]", "im\nage"),
        ("- ![im\n  age]\n\n  [im age]: active.png\n", "![im\n  age]", "im\nage"),
        ("> ![im\nage]\n\n[im age]: active.png\n", "![im\nage]", "im\nage"),
        ("> - ![im\n>   age]\n>\n> [im age]: active.png\n", "![im\n>   age]", "im\nage"),
        ("- [im age]: active.png\n  ![im\n  age]\n", "![im\n  age]", "im\nage"),
        ("> [im age]: active.png\n> ![im\n> age]\n", "![im\n> age]", "im\nage"),
        (
            "> ![im\n> a > ge]\n>\n> [im a > ge]: active.png\n",
            "![im\n> a > ge]",
            "im\na > ge",
        ),
    ],
)
@pytest.mark.parametrize("eol", ["\n", "\r\n"])
def test_container_reference_images_keep_source_tokens_and_embed_the_correct_media(
    source: str, token: str, alt: str, eol: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = (source + "\n![other](active.png)\n").replace("\n", eol)
    token = token.replace("\n", eol)
    document = _assert_authenticated_images(source, token, tmp_path, monkeypatch)
    assert document.inline_shapes[0]._inline.docPr.get("descr") == alt.replace("\n", " ")


@pytest.mark.parametrize("definition", ["", "\n[Source][src]\n\n[src]: https://example.invalid\n"])
def test_quoted_multiline_image_size_does_not_depend_on_reference_definitions(
    definition: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    token = "![Figure](active.png\n> =20x10)"
    source = f"> {token}\n\n![other](active.png)\n{definition}"
    document = _assert_authenticated_images(source, token, tmp_path, monkeypatch, check_original_ast=False)
    shape = document.inline_shapes[0]
    assert shape._inline.docPr.get("descr") == "Figure"
    assert (shape.width, shape.height) == (Inches(20 / 96), Inches(10 / 96))


@pytest.mark.parametrize("size", ["", " =20x10"])
def test_linked_image_embeds_the_bound_resource_inside_its_hyperlink(
    size: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    token = f"![Diagram](active.png{size})"
    source = f"[See {token} details](https://example.invalid/diagram)\n\n![other](active.png)\n"
    document = _assert_authenticated_images(source, token, tmp_path, monkeypatch, check_original_ast=False)
    drawing = document._element.xpath("//w:hyperlink/w:r/w:drawing/wp:inline")[0]
    assert drawing.docPr.get("descr") == "Diagram"
    hyperlink = drawing.getparent().getparent().getparent()
    assert hyperlink.tag == qn("w:hyperlink")
    assert document.part.rels[hyperlink.get(qn("r:id"))].target_ref == "https://example.invalid/diagram"
    assert [text.text for text in hyperlink.iter(qn("w:t"))] == ["See ", " details"]
    assert not list(hyperlink.iter(qn("w:br")))


@pytest.mark.parametrize("fallback", ["extract_text", "keep", "extract_address"])
def test_unresolved_linked_image_uses_the_configured_fallback_without_private_paths(
    fallback: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    token = "![Diagram](active.png =20x10)"
    link = f'[**See** {token} details](#missing "source title")'
    document = _assert_authenticated_images(
        f"{link}\n\n![other](active.png)\n",
        token,
        tmp_path,
        monkeypatch,
        check_original_ast=False,
        fallback=fallback,
    )
    assert not document._element.xpath("//w:hyperlink")
    paragraphs = document.paragraphs
    expected = {"extract_text": "See  details", "keep": link, "extract_address": "#missing"}
    assert any(paragraph.text == expected[fallback] for paragraph in paragraphs)
    assert "{{IMAGE@" not in document._element.xml
    assert "{{DOCWENIMAGE@" not in document._element.xml


@pytest.mark.parametrize("keep_option", ["heading_formatting_mode", "table_header_formatting_mode"])
@pytest.mark.parametrize("token", ['![Figure](authored.png "source title")', "![[authored.png]]"])
def test_keep_formatting_preserves_authored_styles_and_embeds_authenticated_images(
    keep_option: str, token: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    label = f"**Proof** `literal.png` {token}"
    block = f"## {label}" if keep_option == "heading_formatting_mode" else f"| {label} |\n| --- |\n| Data |"
    document = _assert_authenticated_images(
        f"{block}\n\n![other](active.png)\n",
        token,
        tmp_path,
        monkeypatch,
        check_original_ast=False,
        keep_option=keep_option,
    )
    visible = "".join(document._element.xpath("//w:t/text()"))
    assert "**Proof** `literal.png`" in visible
    assert token not in visible
    assert document._element.xpath("//wp:docPr/@title") == ["active.png", "active.png"]
    assert "assets.png" not in document._element.xml
    assert "DOCWENIMAGE@" not in document._element.xml


def test_empty_image_alt_is_distinct_from_a_foreign_drawing_without_description(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    token = "![](active.png)"
    document = _assert_authenticated_images(f"{token}\n\n![other](active.png)\n", token, tmp_path, monkeypatch)
    drawing = document.inline_shapes[0]._inline.docPr
    assert drawing.get("descr") == ""
    explicit = extract_images_from_element(document.element, document.part.related_parts, str(tmp_path / "explicit"))
    assert [item.alt for item in explicit] == ["", "other"]

    del drawing.attrib["descr"]
    foreign = extract_images_from_element(document.element, document.part.related_parts, str(tmp_path / "foreign"))
    assert [item.alt for item in foreign] == [drawing.get("name"), "other"]


@pytest.mark.parametrize("label", ["image omitted", "Image omitted"])
def test_declared_figure_carrier_preserves_caption_without_probing_for_image_bytes(
    label: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "source.md"
    source.write_bytes(f"Figure: Chart ^fig-sample\n\n![{label}]()\n\nSee @[[#^fig-sample]].\n".encode())
    source_ref = FileRef(
        path=str(source),
        format="markdown",
        category="document",
        input_kind="document",
        input_role="source",
        logical_path="source.md",
        media_type="text/markdown",
    )
    request = ConversionRequest(
        request_id="resource-less-figure",
        input_refs=[source_ref],
        target_format="docx",
        output_policy=OutputPolicy(),
        options={"markdown_extensions": {"input": {"captions_references": True}}},
    )
    context = FakeExecutionContext(
        request,
        FakeWorkspaceHandle(str(source), str(tmp_path), tuple(request.input_refs)),
        FakeConfigView(),
        FakeProgressSink(),
        FakeCancellationTokenView(),
        FakePluginLogger(),
        document_style_catalog=build_document_style_catalog({}),
    )

    def forbidden(*args: object, **kwargs: object) -> None:
        raise AssertionError("resource-less image probed for a resource")

    monkeypatch.setattr("docwen_core.links._embed_dispatch.resolve_file_path", forbidden)
    if label == "image omitted":
        monkeypatch.setattr(DeclaredResourceResolver, "resolve_image", forbidden)
    result = MdToDocxConverter().convert(context)
    if label != "image omitted":
        assert not result.success
        assert result.error is not None and "undeclared linked resource" in result.error.message
        return
    assert result.success, result.error
    output = next(artifact.staging_path for artifact in result.artifacts if artifact.kind == "primary")
    document = Document(output)
    assert not document.element.xpath("//w:drawing")
    fields = [node.text or "" for node in document.element.xpath("//w:instrText")]
    assert any("SEQ DW_F_" in field for field in fields)
    assert any("REF " in field for field in fields)
    assert "Chart" in document.element.xml

    markers = [
        marker
        for paragraph in document.element.xpath("//w:p")
        if (marker := resource_less_image_marker(paragraph)) is not None
    ]
    [marker] = markers
    marker.getparent().remove(marker)
    invalid = tmp_path / "without-evidence.docx"
    document.save(str(invalid))
    with pytest.raises(DocxSemanticsV3Error, match="caption paragraph carrier lacks image"):
        DocxSemanticsV3Recovery.load(invalid, Document(str(invalid)))


def _assert_authenticated_images(
    source: str,
    token: str,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    *,
    check_original_ast: bool = True,
    fallback: str = "extract_text",
    keep_option: str | None = None,
) -> DocumentObject:
    source_path = tmp_path / "source.md"
    source_path.write_bytes(source.encode("utf-8"))
    resources = []
    hashes = []
    for directory, color in [("assets", "green"), ("other", "red")]:
        image = tmp_path / f"{directory}.png"
        Image.new("RGB", (6, 4), color).save(image)
        hashes.append(hashlib.sha256(image.read_bytes()).hexdigest())
        resources.append(
            FileRef(
                path=str(image),
                format="png",
                category="image",
                input_kind="resource",
                input_role="linked_resource",
                logical_path=f"{directory}/active.png",
                media_type="image/png",
            )
        )
    source_ref = FileRef(
        path=str(source_path),
        format="markdown",
        category="document",
        input_kind="document",
        input_role="source",
        logical_path="notes/note.md",
        media_type="text/markdown",
    )
    formatting = {keep_option: "keep"} if keep_option else {}
    request = ConversionRequest(
        request_id="reference-images",
        input_refs=[source_ref, *resources],
        target_format="docx",
        output_policy=OutputPolicy(),
        options={
            **formatting,
            "remove_numbering": False,
            "markdown_resource_bindings": {
                "authored_sha256": hashlib.sha256(source.encode()).hexdigest(),
                "images": [
                    {"authored_token": token, "logical_path": "assets/active.png"},
                    {"authored_token": "![other](active.png)", "logical_path": "other/active.png"},
                ],
            },
        },
    )
    context = FakeExecutionContext(
        request,
        FakeWorkspaceHandle(str(source_path), str(tmp_path), tuple(request.input_refs)),
        FakeConfigView({"link": {"non_embed_links": {"markdown_hyperlink_fallback": fallback}}}),
        FakeProgressSink(),
        FakeCancellationTokenView(),
        FakePluginLogger(),
        document_style_catalog=build_document_style_catalog({}),
    )

    def forbidden(*args: object, **kwargs: object) -> None:
        raise AssertionError("declared image attempted filesystem discovery")

    monkeypatch.setattr("docwen_core.links._embed_dispatch.resolve_file_path", forbidden)

    def images(nodes: list[dict[str, Any]]) -> list[dict[str, Any]]:
        return [
            image
            for node in nodes
            for image in ([node] if node["type"] == "image" else images(node.get("children", [])))
        ]

    if check_original_ast:
        ast = create_extended_markdown()(source)
        assert isinstance(ast, list)
        assert [image["attrs"]["url"] for image in images(ast)] == ["active.png", "active.png"]
    result = MdToDocxConverter().convert(context)
    assert result.success, result.error
    output = next(artifact.staging_path for artifact in result.artifacts if artifact.kind == "primary")
    document = Document(output)
    actual = []
    for drawing in document._element.xpath("//w:drawing/wp:inline"):
        relationship_id = drawing.graphic.graphicData.pic.blipFill.blip.embed
        assert relationship_id is not None
        actual.append(hashlib.sha256(document.part.related_parts[relationship_id].blob).hexdigest())
    assert actual == (hashes if fallback == "extract_text" else hashes[1:])
    assert source_path.read_bytes() == source.encode("utf-8")
    return document


@pytest.mark.parametrize(
    "destination,accepted",
    [
        (r"<a\>b.png>", False),
        (r"<a\(b.png>", False),
        ("<a b.png>", True),
        ("a(b.png", True),
        ("a)b.png", True),
        ("a.png junk", False),
        ("a\x00b.png", False),
    ],
)
def test_reference_destination_qualification_matches_the_frozen_renderer(destination: str, accepted: bool) -> None:
    # Mistune's reference grammar currently rejects backslashes in angle
    # targets and accepts unbalanced parentheses in bare block destinations.
    # Source authentication must not silently broaden that renderer grammar.
    source = f"![image]\n\n[image]: {destination}\n"
    ast = create_extended_markdown()(source)
    assert isinstance(ast, list)
    assert (ast[0]["children"][0]["type"] == "image") is accepted
    resolver = DeclaredResourceResolver("note.md", {"asset.png": "/declared.png"})
    binding = {
        "authored_sha256": hashlib.sha256(source.encode()).hexdigest(),
        "images": [{"authored_token": "![image]", "logical_path": "asset.png"}],
    }
    if accepted:
        assert resolver.with_bindings(source, binding).resolve_image("![image]", "unused") == "/declared.png"
    else:
        with pytest.raises(DeclaredResourceError, match="visible authored image"):
            resolver.with_bindings(source, binding)


@pytest.mark.parametrize(
    "definition,accepted",
    [
        *[(f"paragraph\n{char}\n[image]: active.png\n", False) for char in ["\u00a0", "\u2003", "\x85", "\u2028"]],
        ("[^note]:\n[image]: active.png\n", False),
        ("[^note]: text\n[image]: active.png\n", True),
        ("[^note]:\nbody\n[image]: active.png\n", True),
        ("[^note]: text\n\n   \vcontinuation\n[image]: active.png\n", True),
    ],
)
def test_reference_definition_block_eligibility_matches_the_frozen_renderer(definition: str, accepted: bool) -> None:
    source = "![image]\n\n" + definition
    ast = create_extended_markdown()(source)
    assert isinstance(ast, list)
    assert (ast[0]["children"][0]["type"] == "image") is accepted
    resolver = DeclaredResourceResolver("note.md", {"asset.png": "/declared.png"})
    binding = {
        "authored_sha256": hashlib.sha256(source.encode()).hexdigest(),
        "images": [{"authored_token": "![image]", "logical_path": "asset.png"}],
    }
    if accepted:
        assert resolver.with_bindings(source, binding).resolve_image("![image]", "unused") == "/declared.png"
    else:
        with pytest.raises(DeclaredResourceError, match="visible authored image"):
            resolver.with_bindings(source, binding)
