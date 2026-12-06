"""Real ZIP boundary tests for the read-only, request-owned OPC adapter."""

from __future__ import annotations

from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import pytest
from lxml import etree

from docwen_core.opc_identity import MAX_PACKAGE_XML_BYTES
from docwen_core.opc_reader import OpcContentTypes, OpcPackageView

pytestmark = pytest.mark.unit
_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"


def _zip(parts: dict[str, bytes]) -> BytesIO:
    stream = BytesIO()
    with ZipFile(stream, "w", ZIP_DEFLATED) as package:
        for name, payload in parts.items():
            member = ZipInfo(name)
            # ZipInfo normalizes backslashes on Windows. These fixtures must
            # contain the supplied physical name, including deliberately bad names.
            member.filename = name
            member.compress_type = ZIP_DEFLATED
            package.writestr(member, payload)
    return stream


@pytest.mark.parametrize("name", ["[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/media/a.png"])
def test_ascii_equivalent_physical_members_are_rejected(name: str) -> None:
    stream = _zip({name: b"first", name.swapcase(): b"second"})
    before = stream.getvalue()
    with pytest.raises(ValueError, match="duplicate OPC part"):
        OpcPackageView(stream)
    assert not stream.closed
    assert stream.getvalue() == before


@pytest.mark.parametrize("name", ["/absolute.xml", "a/../b.xml", "a//b.xml", "a\\b.xml", "a/./b.xml"])
def test_ambiguous_physical_paths_are_not_repaired(name: str) -> None:
    stream = _zip({name: b"payload"})
    with ZipFile(stream) as package:
        assert package.infolist()[0].orig_filename == name
    with pytest.raises(ValueError, match="ambiguous part name"):
        OpcPackageView(stream)


def test_names_are_ascii_only_and_uri_escapes_remain_literal() -> None:
    with OpcPackageView(_zip({"Ä/A.xml": b"upper", "ä/a.xml": b"lower", "space%20name.xml": b"escaped"})) as view:
        assert view[view.canonical_name("Ä/a.XML")] == b"upper"
        assert view[view.canonical_name("ä/A.XML")] == b"lower"
        assert view[view.canonical_name("space%20NAME.XML")] == b"escaped"
        assert "space name.xml" not in view
        assert "Ä/a.XML" not in view
        with pytest.raises(KeyError):
            _ = view["Ä/a.XML"]


def test_only_existing_internal_targets_are_projected_and_original_bytes_remain() -> None:
    targets = {
        "case": ("Internal", "WORD/DOCUMENT.XML"),
        "external": ("External", "HTTPS://Example.invalid/A%2FB?Case=Keep#Frag"),
        "unknown": ("internal", "WORD/DOCUMENT.XML"),
        "missing": ("Internal", "WORD/MISSING.XML"),
        "escaped": ("Internal", "word/%64ocument.xml"),
        "escape": ("Internal", "../word/document.xml"),
    }
    root = etree.Element(f"{{{_RELS}}}Relationships")
    for identity, (mode, target) in targets.items():
        etree.SubElement(root, f"{{{_RELS}}}Relationship", Id=identity, Type="urn:test", TargetMode=mode, Target=target)
    raw = etree.tostring(root)
    owned = b"<proof> PRESERVE &#x41; original bytes </proof>"
    stream = _zip({"_rels/.rels": raw, "word/document.xml": b"<document/>", "customXml/item1.xml": owned})
    before = stream.getvalue()
    with OpcPackageView(stream) as view:
        projected = etree.fromstring(view.rels_xml_for("/") or b"")
        actual = {item.get("Id"): item.get("Target") for item in projected}
        assert actual == {key: "word/document.xml" if key == "case" else value[1] for key, value in targets.items()}
        assert view[view.canonical_name("_RELS/.RELS")] == raw
        assert view[view.canonical_name("CUSTOMXML/ITEM1.XML")] == owned
    assert stream.getvalue() == before
    assert not stream.closed


@pytest.mark.parametrize("member", ["[Content_Types].xml", "_rels/.rels"])
def test_metadata_limit_rejects_before_decompression(monkeypatch: pytest.MonkeyPatch, member: str) -> None:
    stream = _zip({member: b" " * (MAX_PACKAGE_XML_BYTES + 1)})
    with OpcPackageView(stream) as view:
        opened = []
        original = view._package.open

        def record(*args, **kwargs):
            opened.append(args[0])
            return original(*args, **kwargs)

        monkeypatch.setattr(view._package, "open", record)
        with pytest.raises(ValueError, match="XML exceeds the read limit"):
            if member == "_rels/.rels":
                view.rels_xml_for("/")
            else:
                _ = view.content_types
        assert opened == []


def test_metadata_parse_and_cancellation_close_only_the_owned_zip_handle() -> None:
    stream = _zip({"[Content_Types].xml": b"<broken>"})
    view = OpcPackageView(stream)
    with pytest.raises(etree.XMLSyntaxError), view:
        _ = view.content_types
    assert view._package.fp is None
    assert not stream.closed

    class Cancelled(Exception):
        pass

    armed = False

    def check() -> None:
        if armed:
            raise Cancelled

    view = OpcPackageView(stream, cancel_check=check)
    armed = True
    with pytest.raises(Cancelled), view:
        _ = view.content_types
    assert view._package.fp is None
    assert not stream.closed


def test_content_types_are_ascii_unique_and_parsed_once(monkeypatch: pytest.MonkeyPatch) -> None:
    payload = (
        f'<Types xmlns="{_TYPES}"><Default Extension="XML" ContentType="default"/>'
        '<Override PartName="/word/A.xml" ContentType="override"/>'
        '<Override PartName="/Ä.xml" ContentType="upper"/>'
        '<Override PartName="/ä.xml" ContentType="lower"/></Types>'
    ).encode()
    with OpcPackageView(_zip({"[Content_Types].xml": payload})) as view:
        opened = []
        original = view._package.open

        def record(*args, **kwargs):
            opened.append(args[0].filename)
            return original(*args, **kwargs)

        monkeypatch.setattr(view._package, "open", record)
        assert view.content_types["/WORD/a.XML"] == "override"
        assert view.content_types["/other.xml"] == "default"
        assert view.content_types["/Ä.XML"] == "upper"
        assert view.content_types["/ä.XML"] == "lower"
        assert opened == ["[Content_Types].xml"]


@pytest.mark.parametrize(
    "entries",
    [
        '<Override PartName="/a.xml" ContentType="first"/><Override PartName="/A.XML" ContentType="second"/>',
        '<Default Extension="xml" ContentType="first"/><Default Extension="XML" ContentType="second"/>',
    ],
)
def test_ambiguous_content_types_are_rejected(entries: str) -> None:
    types = OpcContentTypes(f'<Types xmlns="{_TYPES}">{entries}</Types>'.encode())
    with pytest.raises(ValueError, match=r"duplicate|ambiguous"):
        _ = types["/a.xml"]
