"""Resource analysis consumes authored template fields and body slots only."""

import re
from hashlib import sha256
from io import BytesIO
from types import SimpleNamespace

import pytest
from docx import Document

from docwen_core.markdown_analysis import MarkdownAnalysisError, decode_source
from docwen_plugin_markdown.template_errors import TemplatePackageError
from docwen_plugin_markdown.to_docx.analysis import analyze_markdown

pytestmark = pytest.mark.contract
ID = "template.docx." + "a" * 64


def _template(body="{{body}}", header=""):
    doc = Document()
    doc.add_paragraph(body)
    if header:
        doc.sections[0].header.paragraphs[0].text = header
    stream = BytesIO()
    doc.save(stream)
    return stream.getvalue()


def _analyze(template, *segments, config=None, options=None, **kwargs):
    data = "\n\n".join(segments).encode()
    parts = []
    cursor = 0
    for index, text in enumerate(segments, 1):
        parts.append(
            {
                "id": f"s{index}",
                "range": {"start": cursor, "end": cursor + len(text)},
                "sha256": sha256(text.encode()).hexdigest(),
            }
        )
        cursor += len(text) + 2
    source = decode_source(data, input_id="source", sha256=sha256(data).hexdigest(), source_segments=parts)
    return analyze_markdown(
        source,
        options={"template_name": ID, "markdown_extensions": {"input": {}}, **(options or {})},
        template_bytes=template,
        config=config or {},
        **kwargs,
    )


@pytest.mark.parametrize("body", ["{{body}}", "ordinary"])
def test_first_segment_only_header_and_body(body):
    text = "\ufeff---\r\nunused: '[[Skip]]'\r\nfield: ['![[field.png]]', '[[Go]]', '[[Go]]']\r\n---\r\n![x](body.png)"
    second = "---\nfield: '[[Ignore]]'\n---\n![[next.png]]"
    template = _template(body, "{{field}} {{field}}")
    result = _analyze(template, text, second)
    assert result.consumption.template_sha256 == sha256(template).hexdigest()
    requests = result.requests
    assert [r.target for r in requests] == ["Go", "Go"] + (["body.png", "next.png"] if body == "{{body}}" else [])
    assert requests[0].range.start == text.index("[[Go]]")
    assert requests[1].range.start == text.rindex("[[Go]]")
    if body == "{{body}}":
        assert requests[-1].range.start == len(text) + 2 + second.index("![[")


def test_fallback_metadata_and_reserved_anchors_do_not_navigate():
    text = "---\naliases: ['[[Fallback]]']\nsubtitle: '[[Metadata]]'\nbibliography: '[[Reserved]]'\nbody: '[[Body]]'\n---\n"
    assert not _analyze(_template("{{bibliography}}", "{{title}}"), text).requests
    assert not _analyze(_template(), text).requests


@pytest.mark.parametrize("field", ['used: "\\u005b[Escaped]]"', "other: &x '[[Hidden]]'\nused: *x"])
def test_ambiguous_field_mapping_is_rejected(field):
    with pytest.raises(MarkdownAnalysisError, match="field_source_ambiguous"):
        _analyze(_template("{{used}}"), f"---\n{field}\n---\n")


@pytest.mark.parametrize("mode", ["embed", "remove", "extract_text", "keep"])
def test_independent_image_modes(mode):
    text = "![[a.png]] ![b](b.png)"
    config = {"link": {"embed_links": {"wiki_image_mode": mode, "markdown_image_mode": "keep"}}}
    result = _analyze(_template(), text, config=config)
    assert [r.target for r in result.requests] == (["a.png"] if mode == "embed" else [])


def test_policy_change_invalidates_even_empty_requests():
    template = _template()
    initial = _analyze(template, "text")
    assert (
        _analyze(
            template, "text", config={"theme": "dark", "link": {"path_resolution": {"search_dirs": ["private"]}}}
        ).sha256
        == initial.sha256
    )
    for opt in [
        {"locale": "en-US"},
        {"heading_merge_mode": "punct_required"},
        {"remove_numbering": False},
        {"add_numbering": False},
        {"numbering_scheme": "hierarchical_standard"},
        {"heading_numbering_render_mode": "text"},
    ]:
        assert _analyze(template, "text", options=opt).sha256 != initial.sha256
    assert _analyze(_template("{{body}}", "text"), "text").sha256 != initial.sha256
    assert (
        _analyze(template, "text", config={"link": {"embed_links": {"wiki_image_mode": "keep"}}}).sha256
        != initial.sha256
    )


def test_template_rejected_before_body_scan():
    for template in [b"bad", _template("invalid {{body}}")]:
        with pytest.raises(TemplatePackageError):
            _analyze(template, "![x](data:image/png;base64,broken)")


def test_numbering_keeps_authored_source_ranges_and_binds_scheme():
    template = _template()
    text = "# 1. ![x][p]\r\n\r\n[p]: x.png\r\n\r\n[[Here]]"

    def run(pattern):
        registry = SimpleNamespace(get_scheme=lambda _: SimpleNamespace(levels={"level_1": pattern}))
        return _analyze(
            template,
            text,
            options={"add_numbering": True, "remove_numbering": True},
            numbering_registry=registry,
            heading_cleanup_rules=(("number", re.compile(r"^\d+\. "), 1),),
        )

    result = run("{1}. ")
    image, link = result.requests
    assert image.range.start == text.index("![")
    assert image.target_range.start == text.index("x.png")
    assert link.range.start == text.index("[[Here]]")
    assert run("{1}) ").consumption.policy_sha256 != result.consumption.policy_sha256


def _convert(tmp_path, template, segments, bindings, *, config=None, media="image/png"):
    from tests.support.execution import FakeExecutionContext
    from tests.support.workspace import FakeWorkspaceHandle

    from docwen_core.markdown_analysis import BINDING_SCHEMA, MarkdownSource
    from docwen_core.models.file_ref import FileRef
    from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter

    from .conftest import make_context

    analysis = _analyze(template, *segments, config=config)
    text = "\n\n".join(segments)
    input_path = tmp_path / "input.md"
    input_path.write_text(text, encoding="utf8")
    source = MarkdownSource(text, analysis.source, analysis.segments)
    items = [{"id": f"r{i}", **binding} for i, binding in enumerate(bindings, 1)]
    options = {
        "template_name": ID,
        "markdown_extensions": {"input": analysis.extensions.to_dict()},
        "resource_bindings": {
            "schema": BINDING_SCHEMA,
            "analysis_sha256": analysis.sha256,
            "source": analysis.source.to_dict(),
            "items": items,
        },
    }
    binding_data = options.pop("resource_bindings")
    ctx, workspace = make_context(str(input_path), options=options, config_values=config)
    ref = ctx.request.input_refs[0]
    ref.logical_path = "note.md"
    ref.metadata.update(
        markdown_bindings=binding_data,
        markdown_template_bytes=template,
        markdown_analysis=analysis,
        markdown_source=source,
        markdown_analysis_sha256=analysis.sha256,
    )
    refs = [ref]
    for name in {b["input_id"] for b in bindings if "input_id" in b}:
        refs.append(
            FileRef(
                path=str(tmp_path / name),
                format="jpeg" if media == "image/jpeg" else "png",
                category="image",
                logical_path=name,
                input_role="linked_resource",
                media_type=media,
                metadata={"machine_input_id": name},
            )
        )
    active = FakeExecutionContext(
        ctx.request,
        FakeWorkspaceHandle(str(input_path), workspace.staging_dir, tuple(refs)),
        ctx.config,
        ctx.progress,
        ctx.cancellation,
        ctx.logger,
        document_style_catalog=ctx.document_style_catalog,
    )
    return MdToDocxConverter().convert(active)


@pytest.mark.parametrize("syntax", ["![x](a.png)", "![[a.png|22]]", "![x][p]"])
def test_repeated_markers_consume_their_own_bindings(tmp_path, syntax):
    from zipfile import ZipFile

    from PIL import Image

    for name in ("red.png", "blue.png"):
        Image.new("RGB", (7, 8), name.split(".")[0]).save(tmp_path / name)
    text = f"{syntax} {syntax}\n\n[p]: a.png"
    result = _convert(tmp_path, _template(), [text], [{"input_id": "red.png"}, {"input_id": "blue.png"}])
    assert result.success, result.error
    output = result.artifacts[0].staging_path
    assert len(Document(output).inline_shapes) == 2
    with ZipFile(output) as archive:
        assert {archive.read(n) for n in archive.namelist() if n.startswith("word/media/")} == {
            (tmp_path / k).read_bytes() for k in ("red.png", "blue.png")
        }


@pytest.mark.parametrize("variant", ["adobe-cmyk", "no-app0", "jfif", "exif"])
def test_bound_jpeg_reused_in_body_and_hyperlink(tmp_path, variant, monkeypatch):
    from unittest.mock import Mock
    from zipfile import ZipFile

    from PIL import Image

    from docwen_plugin_markdown.to_docx import bound

    path = tmp_path / "resource.jpg"
    if variant == "adobe-cmyk":
        Image.new("CMYK", (10, 8), (0, 255, 255, 0)).save(path, format="JPEG")
        assert path.read_bytes()[6:11] == b"Adobe"
    else:
        exif = Image.Exif()
        exif[0x010E] = "preserve metadata"
        Image.new("RGB", (10, 8), "red").save(path, format="JPEG", exif=exif if variant == "exif" else b"")
        original = path.read_bytes()
        assert original[6:10] == b"JFIF"
        if variant != "jfif":
            # Remove the APP0 segment, leaving either an Exif or a bare JPEG stream.
            path.write_bytes(original[:2] + original[4 + int.from_bytes(original[4:6], "big") :])
    authored = path.read_bytes()
    raster = Mock(wraps=bound._raster)
    monkeypatch.setattr(bound, "_raster", raster)
    source = "![body](a.jpg) [![linked](a.jpg)](https://example.org)"
    result = _convert(tmp_path, _template(), [source], [{"input_id": path.name}] * 2, media="image/jpeg")
    assert result.success, result.error
    raster.assert_called_once()
    assert path.read_bytes() == authored
    with ZipFile(result.artifacts[0].staging_path) as archive:
        xml = archive.read("word/document.xml")
        assert xml.count(b"<w:drawing>") == 2
        assert b"<w:drawing>" in xml.split(b"<w:hyperlink ", 1)[1].split(b"</w:hyperlink>", 1)[0]
        [embedded] = [archive.read(name) for name in archive.namelist() if name.startswith("word/media/")]
    if variant in {"jfif", "exif"}:
        assert embedded == authored
    else:
        assert embedded[6:10] == b"JFIF"
        with Image.open(BytesIO(embedded)) as image:
            assert image.mode == "RGB" and image.size == (10, 8)
            assert image.getpixel((0, 0)) == (254, 0, 0)


@pytest.mark.parametrize(
    "alias",
    ["![a](a.png)", "[here](https://example.org)", "![a][ref]", "![[a.png]]", "![[Other]]", "See [draft]"],
)
def test_bound_wiki_alias_is_literal_metadata(tmp_path, alias):
    template = _template()
    token = f"[[Note|{alias}]]"
    text = f"{token}\n\n[ref]: a.png"
    [request] = _analyze(template, text).requests
    assert (request.id, request.kind, request.target) == ("r1", "wiki_navigation", "Note")
    assert text[request.range.start : request.range.end] == token
    href = "https://example.org/r1"
    result = _convert(tmp_path, template, [text], [{"href": href}])
    assert result.success, result.error
    doc = Document(result.artifacts[0].staging_path)
    [link] = doc.paragraphs[0].hyperlinks
    assert (link.text, link.address) == (alias, href)
    assert doc.paragraphs[0].text == alias
    assert not doc.inline_shapes


@pytest.mark.parametrize("alias", ["![a](a.png)", "[here](https://example.org)", "A *B*"])
def test_bound_yaml_wiki_alias_matches_body_in_each_template_part(tmp_path, alias):
    doc = Document(BytesIO(_template("{{field}}", "{{field}}")))
    doc.add_paragraph("{{body}}")
    stream = BytesIO()
    doc.save(stream)
    template = stream.getvalue()
    token = f"[[Note|{alias}]]"
    text = f"---\nfield: '{token}'\n---\n{token}"
    requests = _analyze(template, text).requests
    assert [(r.kind, r.target, r.range.start) for r in requests] == [
        ("wiki_navigation", "Note", text.index(token)),
        ("wiki_navigation", "Note", text.rindex(token)),
    ]
    field_href, body_href = "https://example.org/field", "https://example.org/body"
    result = _convert(tmp_path, template, [text], [{"href": field_href}, {"href": body_href}])
    assert result.success, result.error
    output = Document(result.artifacts[0].staging_path)
    field, body = output.paragraphs
    for paragraph, href in (
        (output.sections[0].header.paragraphs[0], field_href),
        (field, field_href),
        (body, body_href),
    ):
        (link,) = paragraph.hyperlinks
        assert (paragraph.text, link.text, link.address) == (alias, alias, href)
    assert not output.inline_shapes


def test_bound_wiki_alias_keeps_adjacent_resources_and_link_targets(tmp_path):
    from PIL import Image

    Image.new("RGB", (3, 4), "blue").save(tmp_path / "real.png")
    template = _template()
    alias = "![a](private.png) [here](https://example.org/hidden)"
    text = rf"\![[Note|{alias}]] [![visible](real.png)](https://example.org/outer) [[Next]]"
    assert [request.target for request in _analyze(template, text).requests] == ["Note", "real.png", "Next"]
    result = _convert(
        tmp_path,
        template,
        [text],
        [{"href": "https://example.org/r1"}, {"input_id": "real.png"}, {"href": "https://example.org/r3"}],
    )
    assert result.success, result.error
    paragraph = Document(result.artifacts[0].staging_path).paragraphs[0]
    assert paragraph.text.startswith("!" + alias)
    assert [(link.text, link.address) for link in paragraph.hyperlinks] == [
        (alias, "https://example.org/r1"),
        ("", "https://example.org/outer"),
        ("Next", "https://example.org/r3"),
    ]
    assert paragraph._p.xml.count("<w:drawing>") == 1


def test_header_and_body_navigation_use_different_targets(tmp_path):
    text = "---\nfield: '[[Go]]'\n---\n[[Go]] ![[Note]]"
    result = _convert(
        tmp_path,
        _template(header="{{field}}"),
        [text],
        [{"href": "https://example.org/a"}, {"href": "https://example.org/b"}, {"status": "literal"}],
    )
    assert result.success, result.error
    doc = Document(result.artifacts[0].staging_path)
    assert "https://example.org/a" in {r.target_ref for r in doc.sections[0].header.part.rels.values()}
    assert "https://example.org/b" in {r.target_ref for r in doc.part.rels.values()}
    assert "Go ![[Note]]" in doc.paragraphs[0].text


def test_wrong_raster_type_is_fatal(tmp_path):
    from PIL import Image

    Image.new("RGB", (2, 2), "red").save(tmp_path / "red.png")
    result = _convert(tmp_path, _template(), ["![x](a.png)"], [{"input_id": "red.png"}], media="image/jpeg")
    assert not result.success and not result.artifacts


@pytest.mark.parametrize("mode", ["keep", "remove", "extract_text"])
def test_disabled_modes_require_no_image_inputs(tmp_path, mode):
    config = {"link": {"embed_links": {"wiki_image_mode": mode, "markdown_image_mode": mode}}}
    result = _convert(tmp_path, _template(), ["![[missing.png]] ![lost](lost.png)"], [], config=config)
    assert result.success, result.error
    assert not Document(result.artifacts[0].staging_path).inline_shapes


@pytest.mark.parametrize(
    "source", ["![[a.png]]", "[![x](a.png)](https://example.org)", "[![x][p]](https://example.org)\n\n[p]: a.png"]
)
def test_private_handles_never_reach_document(tmp_path, source):
    from zipfile import ZipFile

    from PIL import Image

    Image.new("RGB", (7, 8), "green").save(tmp_path / "green.png")
    result = _convert(tmp_path, _template(), [source], [{"input_id": "green.png"}])
    assert result.success, result.error
    with ZipFile(result.artifacts[0].staging_path) as archive:
        xml = archive.read("word/document.xml")
        assert b"<w:drawing>" in xml
        assert not re.search(rb"DW[a-f0-9]{40}R[0-9]+Z", xml)
        if source.startswith("["):
            assert b"<w:hyperlink " in xml


@pytest.mark.parametrize("mask", range(16))
def test_grammar_and_shielding_preserve_original_offsets(mask):
    text = "~~~lang\n![[example.png]]\n~~~\n\n# Heading\n\n![real](x.png)\n"
    keys = ("structural_tables", "captions_references", "extended_headings", "typed_endnotes")
    dialect = {key: bool(mask & (1 << i)) for i, key in enumerate(keys)}
    result = _analyze(_template(), text, options={"markdown_extensions": {"input": dialect}})
    assert result.extensions.to_dict() == dialect
    assert [(r.target, r.range.start, r.target_range.start) for r in result.requests] == [
        ("x.png", text.index("![real]"), text.index("x.png"))
    ]


def test_combined_references_never_cross_segments(tmp_path):
    from zipfile import ZipFile

    from PIL import Image

    for name in ("red.png", "blue.png"):
        Image.new("RGB", (7, 8), name.split(".")[0]).save(tmp_path / name)
    note = "# Same\n\n![x][p]\n\n[p]: img.png"
    result = _convert(tmp_path, _template(), [note, note], [{"input_id": "red.png"}, {"input_id": "blue.png"}])
    assert result.success, result.error
    output = result.artifacts[0].staging_path
    assert len(Document(output).inline_shapes) == 2
    with ZipFile(output) as archive:
        assert {archive.read(n) for n in archive.namelist() if n.startswith("word/media/")} == {
            (tmp_path / k).read_bytes() for k in ("red.png", "blue.png")
        }


@pytest.mark.parametrize("title", ["", 'title: ""\n', 'title: "Named"\n'])
def test_bound_alias_title_uses_authored_text_not_resource_handles(tmp_path, title):
    from zipfile import ZipFile

    from docx.oxml.ns import qn

    slots = "{{title}} and {{aliases}}"
    source = "---\n" + title + 'aliases: ["[[Go]]"]\n---\nHello'
    template = _template(slots, slots)
    assert [item.target for item in _analyze(template, source).requests] == ["Go"]
    target = "https://example.org/r1"
    result = _convert(tmp_path, template, [source], [{"href": target}])
    assert result.success, result.error
    path = result.artifacts[0].staging_path
    doc = Document(path)
    expected = "Named" if "Named" in title else "[[Go]]"
    for paragraph in (doc.paragraphs[0], doc.sections[0].header.paragraphs[0]):
        assert paragraph.text == expected + " and Go"
        (link,) = paragraph._p.iter(qn("w:hyperlink"))
        assert paragraph.part.rels[str(link.attrib[qn("r:id")])].target_ref == target
    assert doc.core_properties.title == expected
    with ZipFile(path) as archive:
        for name in archive.namelist():
            if name.endswith((".xml", ".rels")):
                assert not re.search(rb"DW[0-9a-f]{40}R[0-9]+Z", archive.read(name)), name


def test_heading_preview_does_not_open_resources_and_matches_removed_number_or_explicit_id(monkeypatch):
    from docwen_core.links import _embed_dispatch, _non_embed

    def unexpected(*_args, **_kwargs):
        pytest.fail("Navigation analysis attempted resource lookup")

    monkeypatch.setattr(_embed_dispatch, "get_file_type", unexpected)
    monkeypatch.setattr(_non_embed, "resolve_file_path", unexpected)
    text = (
        "# 1. [[Go|Target]] {#explicit}\n\n[![clean](a.png)](#Target) [![number](b.png)](#1.%20Target) "
        "[![id](c.png)](#explicit) [![slug](d.png)](#gotarget)\n\n![[Other.png|alt]]"
    )
    result = _analyze(
        _template(),
        text,
        config={"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep"}}},
        options={"remove_numbering": True},
        heading_cleanup_rules=(("number", re.compile(r"^\d+\. "), 1),),
    )
    assert [item.target for item in result.requests] == ["Go", "a.png", "b.png", "c.png", "Other.png"]


@pytest.mark.parametrize(
    ("mode", "fragment"), [("extract_text", "Target"), ("keep", "gotarget"), ("extract_address", "Go")]
)
def test_heading_preview_uses_effective_wiki_policy(mode, fragment):
    text = f"# [[Go|Target]]\n\n[![x](a.png)](#{fragment})"
    result = _analyze(
        _template(),
        text,
        config={"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep", "wiki_mode": mode}}},
    )
    assert [item.target for item in result.requests] == ["a.png"]


def test_ambiguous_rendered_heading_never_requests_its_hidden_image():
    text = "# [[A|Same]]\n\n# [[B|Same]]\n\n[![x](hidden.png)](#Same)"
    result = _analyze(_template(), text, config={"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep"}}})
    assert [item.target for item in result.requests] == ["A", "B"]


@pytest.mark.parametrize("target", ["#Section", "Note"])
def test_duplicate_authored_embed_heading_is_ambiguous(target):
    heading = f"# ![[{target}|Alias]]\n\n"
    text = heading * 2 + f"[![x](hidden.png)](#{target.strip('#').lower()}alias)"
    result = _analyze(_template(), text, config={"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep"}}})
    assert not any(item.target == "hidden.png" for item in result.requests)


def test_unresolved_image_link_in_heading_controls_following_image_labels():
    text = "# [![X](a.png)](#missing)\n\n[![Y](hidden.png)](#X) [![Z](visible.png)](#xapngmissing)"
    result = _analyze(_template(), text, config={"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep"}}})
    assert [item.target for item in result.requests] == ["visible.png"]


def test_circular_heading_fallback_declines_resource_lookup():
    text = "# X\n\n# [![X](a.png)](#X)"
    with pytest.raises(MarkdownAnalysisError, match="markdown_heading_dependency_ambiguous"):
        _analyze(_template(), text, config={"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep"}}})
    fixed = "# X {#topic}\n\n# [![X](a.png)](#topic)"
    result = _analyze(_template(), fixed, config={"link": {"non_embed_links": {"markdown_hyperlink_fallback": "keep"}}})
    assert [item.target for item in result.requests] == ["a.png"]


@pytest.mark.parametrize("mode", ["apply", "keep", "remove"])
@pytest.mark.parametrize("bound", [False, True])
def test_formatting_preserves_semantic_inlines_in_each_owner(tmp_path, mode, bound):
    from docx.oxml.ns import qn
    from PIL import Image

    from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter

    from .conftest import make_context

    Image.new("RGB", (10, 10), "red").save(tmp_path / "a.png")
    (tmp_path / "note.md").write_text("target", encoding="utf8")
    label = "Units $x+y$ **bold** [![x](a.png)](https://example.org) after [[note]]"
    text = f"## {label}[^a]\n\n{label}[^b]\n\n| {label}[^c] |\n| --- |\n| row |\n\n[^a]: heading\n\n[^b]: body\n\n[^c]: cell"
    config = {
        "conversion": {
            "md_to_docx": {
                "formatting_mode": mode,
                "heading_formatting_mode": mode,
                "table_header_formatting_mode": mode,
            }
        }
    }
    if bound:
        result = _convert(
            tmp_path,
            _template(),
            [text],
            [{"input_id": "a.png"}, {"href": "https://example.org/note"}] * 3,
            config=config,
        )
    else:
        path = tmp_path / "local.md"
        path.write_text(text, encoding="utf8")
        context, _ = make_context(str(path), target_format="docx", config_values=config)
        result = MdToDocxConverter().convert(context)
    assert result.success, result.error
    doc = Document(result.artifacts[0].staging_path)
    assert "docwen-navigation:" not in doc.element.xml
    assert len(set(doc.element.xpath("//w:footnoteReference/@w:id"))) == 3
    heading, body = [p for p in doc.paragraphs if "Units" in p.text]
    header = doc.tables[0].cell(0, 0).paragraphs[0]
    for paragraph in (heading, body, header):
        assert ("**bold**" in paragraph.text) == (mode == "keep")
        assert len(paragraph._p.xpath(".//w:footnoteReference")) == 1
        [bold] = [run for run in paragraph.runs if run.text == "bold"]
        assert bool(bold.bold) == (mode == "apply")
        assert len(paragraph._p.xpath(".//m:oMath")) == 1
        assert len(paragraph._p.xpath("w:hyperlink/w:r/w:drawing")) == 1
        outer, wiki = paragraph.hyperlinks
        assert outer.address == "https://example.org"
        assert wiki.text == "note"
        assert wiki.address == "https://example.org/note" if bound else wiki.address.endswith("note.md")
        [image] = paragraph._p.xpath(".//a:blip")
        assert doc.part.related_parts[image.get(qn("r:embed"))].blob == (tmp_path / "a.png").read_bytes()


@pytest.mark.parametrize("mode", ["apply", "keep", "remove"])
@pytest.mark.parametrize("combined", [False, True])
def test_formatting_preserves_scoped_footnotes_and_their_media(tmp_path, mode, combined):
    from xml.etree import ElementTree as ET
    from zipfile import ZipFile

    from docx.oxml.ns import qn
    from PIL import Image

    from docwen_plugin_markdown.to_docx.converter import MdToDocxConverter

    from .conftest import make_context

    Image.new("RGB", (8, 8), "blue").save(tmp_path / "note.png")
    source = "a[^1]\n\n[^1]: note ![badge](note.png)"
    config = {"conversion": {"md_to_docx": {"formatting_mode": mode}}}
    if combined:
        result = _convert(
            tmp_path, _template(), [source, "b[^1]\n\n[^1]: second"], [{"input_id": "note.png"}], config=config
        )
    else:
        path = tmp_path / "local.md"
        path.write_text(source, encoding="utf8")
        context, _ = make_context(str(path), target_format="docx", config_values=config)
        result = MdToDocxConverter().convert(context)
    assert result.success, result.error
    path = result.artifacts[0].staging_path
    doc = Document(path)
    references = doc.element.xpath("//w:footnoteReference/@w:id")
    assert len(set(references)) == len(references) == 1 + int(combined)
    assert "DOCWEN-FN" not in doc.element.xml
    with ZipFile(path) as archive:
        root = ET.fromstring(archive.read("word/footnotes.xml"))
        notes = {node.get(qn("w:id")): node for node in root}
        assert "note" in "".join(notes[references[0]].itertext())
        if combined:
            assert "second" in "".join(notes[references[1]].itertext())
        [image] = notes[references[0]].iter(qn("a:blip"))
        rels = ET.fromstring(archive.read("word/_rels/footnotes.xml.rels"))
        target = next(rel.attrib["Target"] for rel in rels if rel.get("Id") == image.get(qn("r:embed")))
        assert archive.read("word/" + target) == (tmp_path / "note.png").read_bytes()
