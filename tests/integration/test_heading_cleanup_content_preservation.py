"""Shipped heading cleanup preserves ordinary Unicode text through public routes."""

from __future__ import annotations

import hashlib
import re
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest
from docx import Document

from docwen_application.controller import ApplicationController
from docwen_application.conversion_contracts import ConversionPlanRequest, LocalInputHandle, StagingOutputTarget
from docwen_application.conversion_service import ConversionService
from docwen_bundle.config_port import ConfigPortAdapter
from docwen_bundle.runtime_factory import create_runtime_port
from docwen_core.paths import filesystem_path
from docwen_runtime.config import ConfigLoader
from docwen_runtime.output.artifact_bundle import ArtifactBundleCommitter
from tests.integration._round_trip_helper import docx_to_md, md_to_docx

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]
HEADINGS = (
    "テストタイトル",
    "あいうえお",
    "ㄅ注音",
    "㈱会社",
    "Ⓐ appendix",
    "✓確認",
    "⣿点字",
    "㉠한글 제목",
    "㊥中央",
    "2026 Annual Report",
    "２０２６ 年度工作",
    "2026.12.02 Project Plan",
    "2026.12.2 Project Plan",
    "1.2 Release Notes",
    "1.2.3 Version History",
    "v1.2 功能介绍",
    "U.S. Policy",
    "Chapter 1 Introduction",
    "卷一 总论",
    "Notice: Keep this",
    "\u2060Notice:\u2060 Tagged title",
    "\u2060Notice: Lone marker",
    "AAPI 设计",
    "条款{1} 目标",
    "第一章　总则",
    "1.2 Actions",
    "1) Handwritten",
    "一) 手写",
    "①番号",
    "㊿最終",
)


@pytest.mark.parametrize("handwritten", [False, True])
@pytest.mark.parametrize(
    ("capability", "input_kind"),
    [
        ("convert.markdown_source.to_docx", "markdown"),
        ("convert.docx.to_markdown", "docx"),
        ("transform.markdown.heading_numbering", "markdown"),
    ],
)
def test_real_cleanup_keeps_text_and_removes_only_number_labels(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capability: str, input_kind: str, handwritten: bool
) -> None:
    monkeypatch.setenv("DOCWEN_RUNTIME_ROOT", str(tmp_path / "runtime"))
    source = tmp_path / ("source.docx" if input_kind == "docx" else "source.md")
    if input_kind == "docx":
        document = Document()
        for heading in HEADINGS:
            document.add_heading(heading, level=2)
        document.save(str(source))
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    else:
        source.write_text("\n\n".join("## " + heading for heading in HEADINGS) + "\n", encoding="utf-8")
        media_type = "text/markdown"
    original = source.read_bytes()
    staging = tmp_path / "output"
    staging.mkdir()
    loader = ConfigLoader(user_dir=tmp_path / "config")
    assert loader.update_file_sections(
        "numbering/add.toml",
        {
            "schemes": {
                "custom": {
                    "enabled": True,
                    "level_1": {"format": "Notice: "},
                    "level_2": {"format": "条款{{2.arabic_half}} "},
                    "level_3": {"format": "{3.letter_upper}"},
                }
            }
        },
    )
    if handwritten:
        assert loader.set_value("numbering.cleanup.settings.include_handwritten", True)
    controller = ApplicationController(
        runtime_port=create_runtime_port(config_loader=loader), config_port=ConfigPortAdapter(loader)
    )
    controller.start()
    try:
        service = ConversionService(controller, ArtifactBundleCommitter())
        request = ConversionPlanRequest(
            capability,
            (
                LocalInputHandle(
                    "source",
                    str(source),
                    media_type,
                    len(original),
                    hashlib.sha256(original).hexdigest(),
                    "document",
                    "source",
                    source.name,
                ),
            ),
            StagingOutputTarget(str(staging)),
            {"remove_numbering": True, "add_numbering": False},
        )
        result = service.execute_accepted(service.accept(service.plan(request).plan_id))
        assert result.state == "completed", result.error
        assert result.bundle is not None
        artifact = next(
            a
            for a in result.bundle.artifacts
            if a.media_type
            in {media_type, "text/markdown", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}
        )
        output = filesystem_path(staging / artifact.locator)
        if output.suffix == ".docx":
            headings = [
                p.text
                for p in Document(str(output)).paragraphs
                if p.style is not None and p.style.style_id == "Heading2"
            ]
        else:
            headings = [
                re.sub(r"\\([){}])", r"\1", line[3:])
                for line in output.read_text(encoding="utf-8").splitlines()
                if line.startswith("## ")
            ]
        expected = {
            "\u2060Notice:\u2060 Tagged title": "Tagged title",
            "条款{1} 目标": "目标",
            "第一章　总则": "总则",
            "1.2 Actions": "Actions",
            "①番号": "番号",
            "㊿最終": "最終",
        }
        if handwritten:
            expected.update({"1) Handwritten": "Handwritten", "一) 手写": "手写"})
        assert headings == [expected.get(heading, heading) for heading in HEADINGS]
        assert source.read_bytes() == original
    finally:
        controller.stop()


def test_native_heading_cleanup_preserves_the_separate_ordered_list(tmp_path: Path, round_trip_runtime) -> None:
    source = tmp_path / "source.md"
    original = "## 原生编号标题\n\n2. ## 列表里的标题\n".encode()
    source.write_bytes(original)
    output = md_to_docx(
        round_trip_runtime,
        source,
        tmp_path / "docx",
        options={
            "remove_numbering": False,
            "add_numbering": True,
            "numbering_scheme": "hierarchical_standard",
            "heading_numbering_render_mode": "word_native",
        },
    )
    docx = output.read_bytes()
    kept = docx_to_md(round_trip_runtime, output, tmp_path / "kept")
    removed = docx_to_md(
        round_trip_runtime, output, tmp_path / "removed", request_id="rt-drop-heading-number", preserve_numbering=False
    )

    assert "## 1.1 原生编号标题" in kept.splitlines()
    assert "## 原生编号标题" in removed.splitlines()
    assert "2. ## 列表里的标题" in kept.splitlines()
    assert "2. ## 列表里的标题" in removed.splitlines()
    assert source.read_bytes() == original
    assert output.read_bytes() == docx

    with ZipFile(output) as package:
        numbering = ET.fromstring(package.read("word/numbering.xml"))
        document = ET.fromstring(package.read("word/document.xml"))
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    q = "{" + ns["w"] + "}"
    roles = {}
    for paragraph in document.findall(".//w:p", ns):
        title = "".join(node.text or "" for node in paragraph.findall(".//w:t", ns))
        if title not in {"原生编号标题", "列表里的标题"}:
            continue
        num_id = paragraph.find("w:pPr/w:numPr/w:numId", ns)
        assert num_id is not None
        definition = numbering.find(f"w:num[@w:numId='{num_id.get(q + 'val')}']/w:abstractNumId", ns)
        assert definition is not None
        shape = numbering.find(f"w:abstractNum[@w:abstractNumId='{definition.get(q + 'val')}']/w:multiLevelType", ns)
        assert shape is not None
        roles[title] = shape.get(q + "val")
    assert roles == {"原生编号标题": "multilevel", "列表里的标题": "hybridMultilevel"}
