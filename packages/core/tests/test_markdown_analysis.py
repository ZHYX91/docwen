"""Machine 2.1 Markdown wire identities, independent of any parser, file or template lookup."""

from dataclasses import replace
from hashlib import sha256
from itertools import product, repeat

import pytest

from docwen_core.markdown_analysis import (
    BINDING_SCHEMA,
    Consumption,
    MarkdownAnalysisError,
    ResourceOccurrence,
    build_analysis,
    canonical_json_bytes,
    decode_source,
    resolve_input_extensions,
    validate_bindings,
)
from docwen_core.markdown_extensions import EXTENSION_NAMES, MarkdownExtensions
from docwen_core.models.result import DiagnosticRange as Span

pytestmark = pytest.mark.contract

TEMPLATE = Consumption("template.docx." + "1" * 64, "2" * 64, "3" * 64)
TEXT = "😀e\u0301\r\n![图](a.png)"
IMAGE = ResourceOccurrence("s1", "image", "inline", Span(5, 16), Span(10, 15), "a.png")
WIKI = ResourceOccurrence("s1", "wiki_navigation", "wiki", Span(0, 8), Span(2, 6), "Note")


def _decode(*parts):
    text = "\n\n".join(parts)
    segments = []
    start = 0
    for i, part in enumerate(parts, 1):
        end = start + len(part)
        segments.append(
            {"id": f"s{i}", "range": {"start": start, "end": end}, "sha256": sha256(part.encode()).hexdigest()}
        )
        start = end + 2
    data = text.encode()
    return decode_source(data, input_id="source", sha256=sha256(data).hexdigest(), source_segments=segments)


def _build(*occurrences, text=TEXT):
    return build_analysis(_decode(text), extensions=MarkdownExtensions(), consumption=TEMPLATE, occurrences=occurrences)


def _bindings(analysis, *items):
    return {
        "schema": BINDING_SCHEMA,
        "source": analysis.source.to_dict(),
        "analysis_sha256": analysis.sha256,
        "items": list(items),
    }


def test_node_utf16_and_canonical_file_vector():
    # Generated independently with Node createHash, text.slice(6, 17) and recursively key-sorted JSON.stringify.
    analysis = _build(IMAGE)
    assert analysis.source.sha256 == "ea2dac218ea97ba7fdd1d9942a325a12864f92eab8c233001a3eb331a37d340a"
    assert analysis.requests[0].token_sha256 == "c0acacdca8eba0333cc9419034f62b651622a66b987fe3b211723ca3b6e4588e"
    assert len(analysis.to_bytes()) == 1091
    assert analysis.sha256 == "aca049e007f8fd13229a72af5455c029a9eb45f5b8aa454d2aa900e062bd1f7d"
    assert canonical_json_bytes({"图": "😀", "a": "\n"}) == '{"a":"\\n","图":"😀"}'.encode()
    assert analysis.to_dict()["requests"][0]["range"] == {"start": 5, "end": 16}
    assert "definition_range" not in analysis.to_dict()["requests"][0]


def test_source_boundaries_are_not_inferred_from_blank_lines():
    source = _decode("", "\ufeffa😀\r\n", "", "b")
    assert source.text == "\n\n\ufeffa😀\r\n\n\n\n\nb"
    assert [part.range for part in source.segments] == [Span(0, 0), Span(2, 7), Span(9, 9), Span(11, 12)]
    assert _decode("").segments[0].range == Span(0, 0)
    assert (
        _build(text=source.text).sha256
        != build_analysis(source, extensions=MarkdownExtensions(), consumption=TEMPLATE, occurrences=[]).sha256
    )
    assert len(_decode(*([""] * 256)).segments) == 256
    with pytest.raises(MarkdownAnalysisError):
        _decode(*([""] * 257))


@pytest.mark.parametrize("data", [b"\xff", b"\xed\xa0\x80", b"\xf0\x9f", b"\xc0\x80"])
def test_strict_unicode(data):
    with pytest.raises(MarkdownAnalysisError, match="source_encoding_invalid"):
        decode_source(data, input_id="source", sha256=sha256(data).hexdigest(), source_segments=[])


@pytest.mark.parametrize(
    "change",
    [
        {"id": "s2"},
        {"extra": True},
        {"sha256": "A" * 64},
        {"range": {"start": False, "end": 1}},
        {"range": {"start": 0, "end": 1.0}},
        {"range": {"start": 1, "end": 1}},
        {"range": {"start": 0, "end": 2}},
        {"range": {"start": 0, "end": 1, "extra": False}},
    ],
)
def test_segment_table_is_closed(change):
    item = _decode("a").segments[0].to_dict() | change
    with pytest.raises(MarkdownAnalysisError):
        decode_source(b"a", input_id="a", sha256=sha256(b"a").hexdigest(), source_segments=[item])


def test_source_and_separator_checks_before_parsing():
    items = [part.to_dict() for part in _decode("a", "b").segments]
    for data, identity, table in [
        (b"a\r\nb", sha256(b"a\r\nb").hexdigest(), items),
        (b"a\n\nb", "0" * 64, items),
        (b"a\n\nb", sha256(b"a\n\nb").hexdigest(), items[:1]),
    ]:
        with pytest.raises(MarkdownAnalysisError):
            decode_source(data, input_id="s", sha256=identity, source_segments=table)


def test_sparse_dialect_and_policy_drift_change_identity_even_without_requests():
    config = {"conversion.markdown_extensions.input": {"structural_tables": True}}
    assert resolve_input_extensions({"input": {}}, config).structural_tables
    assert not resolve_input_extensions({"input": {"structural_tables": False}}, config).structural_tables
    hashes = set()
    for values in product((False, True), repeat=4):
        ext = resolve_input_extensions({"input": dict(zip(EXTENSION_NAMES, values, strict=True))}, config)
        hashes.add(build_analysis(_decode(""), extensions=ext, consumption=TEMPLATE, occurrences=[]).sha256)
    assert len(hashes) == 16
    analysis = _build()
    payload = _bindings(analysis)
    assert validate_bindings(analysis, payload, linked_input_ids=[]) == ()
    for key in ("template_sha256", "policy_sha256"):
        other = replace(analysis, consumption=replace(TEMPLATE, **{key: "4" * 64}))
        with pytest.raises(MarkdownAnalysisError, match="analysis_digest_mismatch"):
            validate_bindings(other, payload, linked_input_ids=[])


@pytest.mark.parametrize(
    "value",
    [{}, None, {"input": None}, {"input": {"x": True}}, {"input": {"typed_endnotes": 0}}, {"input": {}, "output": {}}],
)
def test_invalid_dialect(value):
    with pytest.raises(MarkdownAnalysisError, match="markdown_extensions_invalid"):
        resolve_input_extensions(value, {})


def test_shared_definition_is_not_a_second_token_and_reordering_is_stable():
    first = ResourceOccurrence("s1", "image", "full", Span(0, 7), Span(22, 29), "img.png", Span(17, 29))
    second = replace(first, range=Span(8, 15))
    text = "![甲][p] ![甲][p]\n\n[p]: img.png"
    analysis = _build(second, first, text=text)
    assert analysis.requests[0].range == first.range
    assert analysis.requests[0].token_sha256 == analysis.requests[1].token_sha256
    payload = _bindings(analysis, {"id": "r1", "input_id": "photo"}, {"id": "r2", "input_id": "photo"})
    assert [b.input_id for b in validate_bindings(analysis, payload, linked_input_ids=["photo"])] == ["photo", "photo"]
    changed = _build(
        replace(first, target="alt.png"), replace(second, target="alt.png"), text=text.replace("img.png", "alt.png")
    )
    assert changed.requests[0].token_sha256 == analysis.requests[0].token_sha256
    with pytest.raises(MarkdownAnalysisError, match="binding_source_mismatch"):
        validate_bindings(changed, payload, linked_input_ids=["photo"])
    payload["items"].reverse()
    with pytest.raises(MarkdownAnalysisError, match="binding_order_invalid"):
        validate_bindings(analysis, payload, linked_input_ids=["photo"])


@pytest.mark.parametrize(
    "change",
    [
        {"range": Span(5, 17)},
        {"range": Span(5, 5)},
        {"range": Span(True, 16)},
        {"segment_id": "s2"},
        {"target_range": Span(0, 3)},
        {"target_range": Span(11, 10)},
        {"target": "\ud800"},
        {"target": "\0"},
        {"target": "a" * 4097},
        {"kind": "wiki_navigation"},
        {"syntax": "full"},
        {"definition_range": Span(0, 4)},
    ],
)
def test_invalid_occurrence(change):
    with pytest.raises(MarkdownAnalysisError):
        _build(replace(IMAGE, **change))


def test_segment_escape_and_overlap():
    with pytest.raises(MarkdownAnalysisError, match="definition_range_invalid"):
        build_analysis(
            _decode("![甲][p]", "[p]: photo.png"),
            extensions=MarkdownExtensions(),
            consumption=TEMPLATE,
            occurrences=[ResourceOccurrence("s1", "image", "full", Span(0, 7), Span(14, 23), "photo.png", Span(9, 23))],
        )
    with pytest.raises(MarkdownAnalysisError, match="occurrence_overlap"):
        _build(IMAGE, IMAGE)
    with pytest.raises(MarkdownAnalysisError, match="definition_overlap"):
        _build(replace(IMAGE, syntax="full", definition_range=Span(9, 16)))
    with pytest.raises(MarkdownAnalysisError, match="request_limit_exceeded"):
        build_analysis(_decode(""), extensions=MarkdownExtensions(), consumption=TEMPLATE, occurrences=repeat(IMAGE))


@pytest.mark.parametrize(
    "field,ids",
    [
        ({"input_id": "other"}, ["photo"]),
        ({"input_id": "photo"}, ["photo", "other"]),
        ({"input_id": "photo"}, ["photo", "photo"]),
        ({"input_id": "source"}, ["source"]),
        ({"input_id": "photo", "other": True}, ["photo"]),
        ({"input_id": []}, []),
        ({"href": "https://example.com"}, []),
        ({"status": "literal"}, []),
    ],
)
def test_binding_must_consume_exactly_declared_inputs(field, ids):
    analysis = _build(IMAGE)
    with pytest.raises(MarkdownAnalysisError):
        validate_bindings(analysis, _bindings(analysis, {"id": "r1", **field}), linked_input_ids=ids)


def test_binding_exact_source_and_occurrence_kind():
    analysis = _build(replace(WIKI, kind="wiki_embed", range=Span(0, 9), target_range=Span(3, 7)), text="![[Note]]")
    literal = _bindings(analysis, {"id": "r1", "status": "literal"})
    assert validate_bindings(analysis, literal, linked_input_ids=[])[0].status == "literal"
    assert (
        validate_bindings(analysis, _bindings(analysis, {"id": "r1", "input_id": "p"}), linked_input_ids=["p"])[
            0
        ].input_id
        == "p"
    )
    for bad in ({"items": []}, {"extra": 1}, {"schema": "v2"}, {"source": literal["source"] | {"offset_base": False}}):
        with pytest.raises(MarkdownAnalysisError):
            validate_bindings(analysis, literal | bad, linked_input_ids=[])


@pytest.mark.parametrize(
    "href",
    ["obsidian://open?vault=笔记&file=foo%2Fnote.md%23heading", "https://example.com/x", "mailto:user@example.com"],
)
def test_allowed_navigation(href):
    analysis = _build(WIKI, text="[[Note]]")
    assert (
        validate_bindings(analysis, _bindings(analysis, {"id": "r1", "href": href}), linked_input_ids=[])[0].href
        == href
    )


@pytest.mark.parametrize(
    "href",
    [
        "obsidian://command?vault=a&file=b",
        "obsidian://open?vault=a&file=..%2Fx",
        "obsidian://open?vault=a&file=%2Ftmp",
        "obsidian://open?vault=a&file=C%3A%2Ftmp",
        "obsidian://open?vault=a&file=x&file=y",
        "obsidian://open?vault=a&file=foo%00bar",
        "obsidian://open?vault=a&file=foo%ZZ",
        "obsidian://open?vault=a&file=foo%5Cbar",
        "file:///tmp/path",
        "https://user:pass@example.com",
        "mailto:a%0db",
        pytest.param("https://example.com/" + "a" * 4096, id="uri_too_long"),
    ],
)
def test_rejected_navigation(href):
    analysis = _build(WIKI, text="[[Note]]")
    with pytest.raises(MarkdownAnalysisError, match="navigation_invalid"):
        validate_bindings(analysis, _bindings(analysis, {"id": "r1", "href": href}), linked_input_ids=[])


def test_single_definition_cannot_resolve_to_two_destinations():
    first = ResourceOccurrence("s1", "image", "full", Span(0, 7), Span(22, 29), "img.png", Span(17, 29))
    with pytest.raises(MarkdownAnalysisError, match="definition_target_conflict"):
        _build(first, replace(first, range=Span(8, 15), target="alt.png"), text="![甲][p] ![甲][p]\n\n[p]: img.png")


def test_precise_byte_boundaries(monkeypatch):
    from docwen_core.markdown_analysis import _analysis, _source
    from docwen_core.markdown_analysis import _bindings as wire

    size = len(TEXT.encode())
    monkeypatch.setattr(_source, "MAX_SOURCE_BYTES", size)
    assert _decode(TEXT).text == TEXT
    with pytest.raises(MarkdownAnalysisError, match="source_size_invalid"):
        _decode(TEXT + "a")

    analysis = _build(WIKI, text="[[Note]]")
    count = len(analysis.to_bytes())
    monkeypatch.setattr(_analysis, "MAX_ANALYSIS_BYTES", count)
    assert _build(WIKI, text="[[Note]]").sha256 == analysis.sha256
    with pytest.raises(MarkdownAnalysisError, match="analysis_size_exceeded"):
        _build(replace(WIKI, target="Note2"), text="[[Note]]")

    value = _bindings(analysis, {"id": "r1", "href": "obsidian://open?vault=笔记&file=图"})
    monkeypatch.setattr(wire, "MAX_BINDING_BYTES", len(canonical_json_bytes(value)))
    assert validate_bindings(analysis, value, linked_input_ids=[])[0].id == "r1"
    value["items"][0]["href"] += "a"
    with pytest.raises(MarkdownAnalysisError, match="binding_size_exceeded"):
        validate_bindings(analysis, value, linked_input_ids=[])


def test_literal_input_limit_and_closed_consumption():
    analysis = _build(IMAGE)
    with pytest.raises(MarkdownAnalysisError, match="linked_input_invalid"):
        validate_bindings(
            analysis,
            _bindings(analysis, {"id": "r1", "input_id": "p0"}),
            linked_input_ids=(f"p{i}" for i in range(256)),
        )
    for change in (
        {"template_id": "path/to/template.docx"},
        {"template_sha256": "Z" * 64},
        {"policy_sha256": "a" * 63},
    ):
        with pytest.raises(MarkdownAnalysisError, match="consumption_invalid"):
            replace(TEMPLATE, **change)


def test_request_limit_accepts_exact_count_and_hashes_in_source_order():
    from docwen_core.markdown_analysis import MAX_REQUESTS

    token = "[[Note]]"
    requests = (
        replace(WIKI, range=Span(i, i + 8), target_range=Span(i + 2, i + 6)) for i in range(0, MAX_REQUESTS * 8, 8)
    )
    analysis = build_analysis(
        _decode(token * MAX_REQUESTS), extensions=MarkdownExtensions(), consumption=TEMPLATE, occurrences=requests
    )
    assert analysis.requests[-1].id == f"r{MAX_REQUESTS}"
    assert analysis.requests[-1].token_sha256 == analysis.requests[0].token_sha256


@pytest.mark.parametrize("width", [False, -1, 1.0, 33554433])
def test_reference_prefix_width_is_a_bounded_code_point_count(width):
    text = "![x][a\n> b]\n\n[a b]: a.png"
    image = ResourceOccurrence(
        "s1",
        "image",
        "full",
        Span(0, text.index("]\n") + 1),
        Span(text.index("a.png"), len(text)),
        "a.png",
        Span(text.index("[a b]"), len(text)),
        (width,),
    )
    with pytest.raises(MarkdownAnalysisError, match="reference_prefixes_invalid"):
        _build(image, text=text)
    with pytest.raises(MarkdownAnalysisError, match="unexpected_reference_prefixes"):
        _build(replace(IMAGE, definition_prefixes=(width,)))


def test_shared_definition_prefixes_are_charged_on_every_use(monkeypatch):
    from docwen_core.markdown_analysis import _analysis

    definition = "[a\n> b]: a.png"
    text = "![a b] ![a b]\n\n" + definition
    first = ResourceOccurrence(
        "s1",
        "image",
        "shortcut",
        Span(0, 6),
        Span(len(text) - 5, len(text)),
        "a.png",
        Span(text.index(definition), len(text)),
        (),
        (2,),
    )
    second = replace(first, range=Span(7, 13))
    result = _build(first, second, text=text)
    assert [q["definition_prefixes"] for q in result.to_dict()["requests"]] == [[2], [2]]
    with pytest.raises(MarkdownAnalysisError, match="definition_target_conflict"):
        _build(first, replace(second, definition_prefixes=(0,)), text=text)
    monkeypatch.setattr(_analysis, "MAX_ANALYSIS_BYTES", 9)
    monkeypatch.setattr(
        _analysis.MarkdownAnalysis, "to_bytes", lambda self: pytest.fail("must stop before full serialization")
    )
    with pytest.raises(MarkdownAnalysisError, match="analysis_size_exceeded"):
        _build(first, second, text=text)
