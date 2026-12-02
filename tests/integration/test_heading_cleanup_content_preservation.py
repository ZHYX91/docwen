"""Shipped heading cleanup preserves ordinary Unicode text through public routes."""

from __future__ import annotations

import hashlib
from pathlib import Path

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
    "①番号",
    "㊿最終",
)
EXPECTED = (*HEADINGS[:-2], "番号", "最終")


@pytest.mark.parametrize(
    ("capability", "input_kind"),
    [
        ("convert.markdown_source.to_docx", "markdown"),
        ("convert.docx.to_markdown", "docx"),
        ("transform.markdown.heading_numbering", "markdown"),
    ],
)
def test_real_default_cleanup_keeps_text_and_removes_only_number_labels(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capability: str, input_kind: str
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
                line.lstrip("# ") for line in output.read_text(encoding="utf-8").splitlines() if line.startswith("## ")
            ]
        assert headings == list(EXPECTED)
        assert source.read_bytes() == original
    finally:
        controller.stop()
