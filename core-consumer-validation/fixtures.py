"""Synthetic cases and independent readback of the Word files published by each host."""

import argparse
import base64
import hashlib
import json
import posixpath
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


PNG = "iVBORw0KGgoAAAANSUhEUgAAAAYAAAAGCAIAAABvrngfAAAAE0lEQVR4nGNk+M+ABpjQBagrBAByrgELM2WLhgAAAABJRU5ErkJggg=="
TARGET = "https://example.invalid/core-linked-image"
HEADING = "Repeated heading witness"
LEFT = "First reply jump witness"
RIGHT = "Second reply jump witness"
AMBIGUOUS = "Ambiguous jump witness"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def sha256(data):
    return hashlib.sha256(data).hexdigest()


def prepare(directory):
    directory.mkdir(parents=True, exist_ok=False)
    (directory / "probe.png").write_bytes(base64.b64decode(PNG, validate=True))
    (directory / "inline.md").write_text(
        f"# Inline image witness\n\n![Inline raster](data:image/png;base64,{PNG})\n", encoding="utf-8"
    )
    quoted = "# Quote image witness\n\n> ![Quoted raster](probe.png\n> =35x17)\n"
    (directory / "quoted.md").write_text(quoted, encoding="utf-8")
    (directory / "quoted-with-definition.md").write_text(
        quoted + "\n[Other link][other]\n\n[other]: https://example.invalid/other\n", encoding="utf-8"
    )
    (directory / "linked.md").write_text(
        f"# Linked image witness\n\n[![Linked raster](probe.png)]({TARGET})\n", encoding="utf-8"
    )
    (directory / "linked-sized.md").write_text(
        f"# Linked image witness\n\n[![Linked raster](probe.png =35x17)]({TARGET})\n", encoding="utf-8"
    )
    (directory / "escaped-alt.md").write_text(
        "# Image description witness\n\n![Total \\] March](probe.png)\n", encoding="utf-8"
    )
    (directory / "first-reply.md").write_text(
        f"## {HEADING} {{#docwen-first-target}}\n\n[{LEFT}](#docwen-first-target)\n\n"
        f"[{AMBIGUOUS}](#repeated-heading-witness)\n", encoding="utf-8"
    )
    (directory / "second-reply.md").write_text(
        f"## {HEADING} {{#docwen-second-target}}\n\n[{RIGHT}](#docwen-second-target)\n", encoding="utf-8"
    )
    (directory / "navigation.md").write_text(
        (directory / "first-reply.md").read_text(encoding="utf-8") + "\n---\n\n"
        + (directory / "second-reply.md").read_text(encoding="utf-8"), encoding="utf-8"
    )


def paragraph_text(element):
    return "".join(node.text or "" for node in element.iter(W + "t"))


def drawing_media(package, drawing, relationships):
    relation_id = drawing.find(".//" + A + "blip").get(R + "embed")
    target = relationships[relation_id].attrib["Target"]
    member = target.lstrip("/") if target.startswith("/") else posixpath.normpath("word/" + target)
    assert member.startswith("word/media/"), member
    return package.read(member)


def inspect(path, case):
    with ZipFile(path) as package:
        document = ET.fromstring(package.read("word/document.xml"))
        relationships = {
            row.attrib["Id"]: row
            for row in ET.fromstring(package.read("word/_rels/document.xml.rels"))
        }
        report = {"case": case, "file": path.name, "sha256": sha256(path.read_bytes())}
        if case == "navigation":
            paragraphs = list(document.iter(W + "p"))
            bookmarks = [
                [node.get(W + "name") for node in paragraph.iter(W + "bookmarkStart")]
                for paragraph in paragraphs if paragraph_text(paragraph) == HEADING
            ]
            assert len(bookmarks) == 2 and all(len(group) == 1 for group in bookmarks), bookmarks
            first, second = (group[0] for group in bookmarks)
            assert first and second and first != second, bookmarks
            anchors = {
                paragraph_text(link): link.get(W + "anchor")
                for link in document.iter(W + "hyperlink")
            }
            assert anchors.get(LEFT) == first and anchors.get(RIGHT) == second, anchors
            assert AMBIGUOUS in paragraph_text(document) and AMBIGUOUS not in anchors, anchors
            report["bookmarks"] = {LEFT: first, RIGHT: second}
            return report

        alt = {"inline": "Inline raster", "quoted": "Quoted raster", "quoted-with-definition": "Quoted raster",
               "linked": "Linked raster", "linked-sized": "Linked raster", "escaped-alt": "Total ] March"}[case]
        drawings = [
            item for item in document.iter(W + "drawing") if any(
                prop.get("descr") == alt for prop in item.iter(WP + "docPr")
            )
        ]
        assert len(drawings) == 1, f"Expected one drawing labelled {alt!r} in {path.name}"
        drawing = drawings[0]
        payload = drawing_media(package, drawing, relationships)
        assert payload == base64.b64decode(PNG), f"Different bytes embedded for {alt!r}"
        report["mediaSha256"] = sha256(payload)
        if case in {"quoted", "quoted-with-definition", "linked-sized"}:
            extent = drawing.find(".//" + WP + "extent")
            assert extent is not None
            dimensions = int(extent.get("cx")) / 9525, int(extent.get("cy")) / 9525
            assert dimensions == (35, 17), dimensions
            report["drawingPixels"] = dimensions
        if case in {"linked", "linked-sized"}:
            target_links = [link for link in document.iter(W + "hyperlink") if drawing in list(link.iter(W + "drawing"))]
            assert len(target_links) == 1, f"Image does not itself link to {TARGET}"
            link = relationships[target_links[0].get(R + "id")]
            assert link.attrib["TargetMode"] == "External" and link.attrib["Target"] == TARGET, link.attrib
            report["imageHyperlink"] = TARGET
        return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    commands = parser.add_subparsers(dest="command", required=True)
    write = commands.add_parser("prepare")
    write.add_argument("directory", type=Path)
    read = commands.add_parser("inspect")
    read.add_argument("case")
    read.add_argument("docx", type=Path)
    args = parser.parse_args()
    if args.command == "prepare":
        prepare(args.directory)
    else:
        print(json.dumps(inspect(args.docx, args.case), indent=2))
