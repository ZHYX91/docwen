"""Source-bound resource requests use the existing Markdown grammar."""

from itertools import product

import pytest

from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links._embed_dispatch import process_single_embed
from docwen_core.links.resource_occurrences import reference_label_source, resource_occurrences
from docwen_core.markdown_analysis import MarkdownAnalysisError, ResourceOccurrence
from docwen_core.markdown_extensions import MarkdownExtensions
from docwen_core.models.result import DiagnosticRange

pytestmark = pytest.mark.contract


def parse(text: str, *, field: bool = False, offset: int = 0, policy: LinkRuntimeConfig | None = None):
    return resource_occurrences(
        text,
        segment_id="s2",
        offset=offset,
        extensions=MarkdownExtensions(),
        link_config=policy or LinkRuntimeConfig(),
        field=field,
    )


def test_repeated_definition_and_token_ranges() -> None:
    text = "![甲][p] ![甲][p]\n\n[p]: img.png"
    assert parse(text) == tuple(
        ResourceOccurrence(
            "s2",
            "image",
            "full",
            DiagnosticRange(i, i + 7),
            DiagnosticRange(22, 29),
            "img.png",
            DiagnosticRange(17, 29),
        )
        for i in (0, 8)
    )


@pytest.mark.parametrize("eol", ["\n", "\r", "\r\n"])
def test_forward_definition_in_container(eol: str) -> None:
    definition = eol.join(["> [P]:", ">   <图 x.png>", '>   "title"']) + eol
    text = eol.join(["\ufeff😀 [![a][p]](url) ![p][] ![p]", "", definition, "[p]: ignored"])
    items = parse(text, offset=25)
    assert [item.syntax for item in items] == ["full", "collapsed", "shortcut"]
    for item in items:
        assert item.definition_range == DiagnosticRange(25 + text.index(">"), 25 + text.index(">") + len(definition))
        assert text[item.target_range.start - 25 : item.target_range.end - 25] == "图 x.png"
        assert item.target == "%E5%9B%BE%20x.png"


@pytest.mark.parametrize(
    ("raw", "target"),
    [
        (r"photo\#tag.png", "photo%23tag.png"),
        (r"photo\?tag.png", "photo%3Ftag.png"),
        (r"my\%20.png", "my%2520.png"),
        ("my&#37;20.png", "my%20.png"),
        ("my&amp;#37;.png", "my&#37;.png"),
        ("my%3ftag.png", "my%3ftag.png"),
    ],
)
def test_single_pass_target(raw: str, target: str) -> None:
    text = f"![x]( {raw} =30x20) ![ref]\n\n[ref]: {raw} 'title'"
    items = parse(text)
    assert [item.target for item in items] == [target, target]
    assert [item.target_range.start for item in items] == [text.index(raw), text.rindex(raw)]


@pytest.mark.parametrize("flags", product([True, False], repeat=4))
def test_visibility(flags: tuple[bool, bool, bool, bool]) -> None:
    text = (
        "\ufeff---\r\na: '[[meta]]'\r\n---\r\n"
        "~~~\n![[code]]\n~~~\n\n"
        "%% ![[comment]] %% <!-- ![[hidden]] --> \x60![[code]]\x60 $![[x]]$ @[[foo#^target]] "
        "[[#local]] [[#^block]] [x](#internal) [![alt](a.png)](https://example.org) "
        "![[ b.JPG#part\\|20]] [[ note#heading |alias]] ![[page]]"
    )
    items = resource_occurrences(
        text, segment_id="s1", offset=0, extensions=MarkdownExtensions(*flags), link_config=LinkRuntimeConfig()
    )
    assert [(item.kind, item.target) for item in items] == [
        ("image", "a.png"),
        ("image", "b.JPG#part"),
        ("wiki_navigation", "note#heading"),
        ("wiki_embed", "page"),
    ]
    for item in items:
        assert text[item.target_range.start : item.target_range.end] == item.target


def test_escapes_and_scope() -> None:
    text = r"\![no](a.png) \\![yes](b.png) \[[no]] \\[[yes]] \![[navigation]] ![unbound]"
    assert [v.target for v in parse(text)] == ["b.png", "yes", "navigation"]
    assert not parse("[unbound]: a.png")
    assert not parse("![unbound]")


def test_comments_do_not_supply_definitions() -> None:
    text = "![p]\n\n%%\n\n[p]: wrong.png\n\n%%\n\n[p]: right.png"
    assert [item.target for item in parse(text)] == ["right.png"]


@pytest.mark.parametrize("mode", ["extract_text", "keep", "remove"])
def test_policy_and_fields(mode: str) -> None:
    text = "![x](data:broken) ![[photo.png]] [[note]]"
    assert not parse(
        text,
        policy=LinkRuntimeConfig(embed_markdown_image_mode=mode, embed_wiki_image_mode=mode, non_embed_wiki_mode=mode),
    )
    assert [item.target for item in parse(text, policy=LinkRuntimeConfig(embed_markdown_image_mode=mode))] == [
        "photo.png",
        "note",
    ]
    assert [item.target for item in parse("![[x]] ![a [[skip]]](x.png) [[note]]", field=True)] == ["note"]


@pytest.mark.parametrize(
    "text",
    [
        "![[data:image/png;base64,AA==]]",
        "![x](data:image/png;base64,AA==)",
        "![x](https://example.org/x.png)",
        "![[//host/photo.png]]",
    ],
)
def test_invalid_image_stops(text: str) -> None:
    with pytest.raises(MarkdownAnalysisError):
        parse(text)


def test_inline_data_does_not_require_host() -> None:
    png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
    assert not parse(f"![x](data:image/png;base64,{png})")


def test_shared_target_preserves_every_occurrence() -> None:
    items = parse("![x][p] " * 1000 + "\n\n[p]: same.png")
    assert len(items) == 1000
    assert [item.range.start for item in items] == list(range(0, 8000, 8))
    assert {item.target for item in items} == {"same.png"}


def test_cancellation_during_scan() -> None:
    checks = 0

    def cancel() -> None:
        nonlocal checks
        checks += 1
        if checks == 3:
            raise InterruptedError

    with pytest.raises(InterruptedError):
        resource_occurrences(
            "![x](a.png)\n\n![[b.png]]",
            segment_id="s1",
            offset=0,
            extensions=MarkdownExtensions(),
            link_config=LinkRuntimeConfig(),
            cancellation_check=cancel,
        )


def test_unicode_coordinates_and_segment_offset() -> None:
    (item,) = parse("😀e\u0301\r\n![图](a.png)", offset=37)
    assert item.range == DiagnosticRange(42, 53)
    assert item.target_range == DiagnosticRange(47, 52)


def test_earlier_owners_do_not_consume_later_comments() -> None:
    text = "![x](a.png) [[a]] %% [[hidden]] %% [[b]] <!-- ![[hidden]] --> [[c]]"
    assert [item.target for item in parse(text)] == ["a.png", "a", "b", "c"]


@pytest.mark.parametrize(
    ("token", "label"),
    [
        ("![a][p]", "a"),
        ("![b][]", "b"),
        ("![c]", "c"),
        (r"![a\] [b]][p]", r"a\] [b]"),
        ("![a\r\n> b][p]", "a\r\n> b"),
        ("![][p]", ""),
    ],
)
def test_reference_label_source(token: str, label: str) -> None:
    assert reference_label_source(token) == label


@pytest.mark.parametrize("token", ["![broken", "![a](b)", "![a][b] tail", "[a]"])
def test_invalid_label_source(token: str) -> None:
    with pytest.raises(MarkdownAnalysisError):
        reference_label_source(token)


@pytest.mark.parametrize("mode", ["keep", "remove", "extract_text"])
@pytest.mark.parametrize(
    ("target", "label", "display"),
    [
        ("folder/图.png", None, "图.png"),
        ("data:image/png;base64,AA==", None, ""),
        ("x.png", "alias", "alias"),
    ],
)
def test_declared_non_embed_never_resolves(mode: str, target: str, label: str | None, display: str) -> None:
    def forbidden(token: str, link: str) -> str:
        raise AssertionError("non-consuming mode must not request an image")

    original = f"![[{target}]]"
    assert (
        process_single_embed(
            target, original, "source.md", None, 0, image_mode=mode, display_text=label, declared_image=forbidden
        )
        == {"keep": original, "remove": "", "extract_text": display}[mode]
    )


def test_wiki_percentages_are_literal_names() -> None:
    names = ["Progress 100%", "翻译稿 60%", "100%.png", "A%20B.png"]
    items = parse("[[Progress 100%]] [[翻译稿 60%]] ![[100%.png]] ![[A%20B.png]]")
    assert [item.target for item in items] == names
    assert [item.kind for item in items] == ["wiki_navigation", "wiki_navigation", "image", "image"]


def test_wiki_alias_can_own_bracket_only_outside_an_outer_link_label():
    token = "![[photo.png|Alt]]"
    text = f"😀 {token}] [{token}](https://example.org) [{token}][Ref]\n\n[ref]: https://example.org"
    items = parse(text, offset=7)
    assert [text[item.range.start - 7 : item.range.end - 7] for item in items] == [token + "]", token, token]
    assert [text[item.target_range.start - 7 : item.target_range.end - 7] for item in items] == ["photo.png"] * 3
    assert parse(text, policy=LinkRuntimeConfig(non_embed_markdown_mode="keep")) == parse(text[: text.index(" [")])


@pytest.mark.parametrize("eol", ["\n", "\r", "\r\n"])
@pytest.mark.parametrize("bom", ["", "\ufeff"])
@pytest.mark.parametrize(
    ("before", "spaces", "expected", "width"),
    [
        ("[z]: z.png\n", 6, "a.png", 8),
        ("$$m$$\n", 6, "a.png", 8),
        ("<pre>\n</pre>\n", 6, "a.png", 8),
        ("paragraph\n", 6, "b.png", 0),
        ("", 6, "a.png", 8),
        ("", 7, "b.png", 3),
    ],
)
def test_reference_prefixes_follow_the_actual_block_and_bom(bom, before, spaces, expected, width, eol):
    text = (bom + before + "2. > ![x][a\n" + " " * spaces + "> b]\n\n[a b]: a.png\n[a > b]: b.png").replace("\n", eol)
    [item] = parse(text, offset=31)
    assert (item.target, item.reference_prefixes, item.definition_prefixes) == (expected, (width,), ())
    assert item.range.start == 31 + text.index("![")
    assert item.target_range.start == 31 + text.index(expected)


@pytest.mark.parametrize(
    ("token", "syntax", "prefixes"),
    [
        ("![alt\n> only][a\n> 😀\nb]", "full", (2, 0)),
        ("![a\n> 😀\nb][]", "collapsed", (2, 0)),
        ("![a\n> 😀\nb]", "shortcut", (2, 0)),
    ],
)
@pytest.mark.parametrize("eol", ["\n", "\r", "\r\n"])
def test_only_selected_label_lines_supply_shared_prefixes(token, syntax, prefixes, eol):
    definition = '> [a\n> 😀\n>b]:\n>   active.png\n>   "title\n>   more"\n'
    text = (f"> {token}\n\n![second][a 😀 b]\n\n" + definition).replace("\n", eol)
    first, second = parse(text)
    assert first.syntax == syntax
    assert first.reference_prefixes == prefixes
    assert second.reference_prefixes == ()
    assert first.definition_prefixes == (2, 1)
    assert first.definition_prefixes is second.definition_prefixes
    assert first.definition_range == second.definition_range
    assert first.target == second.target == "active.png"


@pytest.mark.parametrize(
    ("heading", "lead", "continuation"),
    [
        ("> # Title", "", "> "),
        ("> > # Title", "> ", "> > "),
    ],
)
def test_lazy_definition_inherits_missing_quote_levels(heading, lead, continuation):
    definition = f"{lead}[a\n{continuation}b]: active.png"
    source = f"{heading}\n{definition}\n\n| Pair |\n| --- |\n| ![a b] |"
    [item] = parse(source)
    assert item.definition_prefixes == (len(continuation),)
    assert item.definition_range == DiagnosticRange(len(heading) + 1, len(heading) + 2 + len(definition))
    assert item.reference_prefixes == ()


def test_linked_reference_image_inherits_outer_container_projection():
    source = "2. > [pre ![x][a\n      > b]](https://example.org)\n\n[a b]: a.png\n[a > b]: b.png"
    [item] = parse(source)
    assert item.target == "a.png" and item.reference_prefixes == (8,)
