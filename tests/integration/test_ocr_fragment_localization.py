"""Localized OCR sidecars retain request labels across document families."""

import base64
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook
from openpyxl.drawing.image import Image as WorksheetImage
from PIL import Image

from docwen_core.formats import get_category
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest, OutputPolicy
from docwen_core.text.ocr import OcrOutcome, OcrStatus

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate]


def _source(tmp_path: Path, fmt: str) -> Path:
    picture = tmp_path / "sample.png"
    with Image.new("RGB", (24, 24), "red") as image:
        image.save(picture)
    source = tmp_path / f"note.{fmt}"
    if fmt == "docx":
        doc = Document()
        doc.add_picture(str(picture))
        doc.save(source)
    elif fmt == "xlsx":
        book = Workbook()
        sheet = book.worksheets[0]
        sheet["A1"] = "sample"
        sheet.add_image(WorksheetImage(str(picture)), "A1")
        book.save(source)
        book.close()
    else:
        data = base64.b64encode(picture.read_bytes()).decode("ascii")
        source.write_text(
            f'<!doctype html><html><body><img src="data:image/png;base64,{data}"></body></html>', encoding="utf8"
        )
    return source


@pytest.mark.parametrize("fmt", ["docx", "xlsx", "html"])
@pytest.mark.parametrize("custom", [False, True])
def test_sidecar_uses_request_title_and_yaml_labels(round_trip_runtime, tmp_path, monkeypatch, fmt, custom):
    source = _source(tmp_path, fmt)

    def recognize(*args, **kwargs):
        return OcrOutcome(OcrStatus.SUCCESS, text="hello")

    monkeypatch.setattr("docwen_core.text.ocr.run_ocr_outcome", recognize)
    monkeypatch.setattr("docwen_plugin_markup.markdown_resources.run_ocr_outcome", recognize)
    request = ConversionRequest(
        request_id=f"localized-ocr-{fmt}-{custom}",
        input_refs=[
            FileRef(path=str(source), format=fmt, category=get_category(fmt), size_bytes=source.stat().st_size)
        ],
        target_format="md",
        output_policy=OutputPolicy(output_dir=str(tmp_path / "out")),
        options={
            "locale": "de_DE",
            "to_md_enable_ocr": True,
            "to_md_keep_images": True,
            "ocr_placement": "image_md",
            "image_mode": "file",
            **({"yaml_key_labels": {"title": "Eigener Titel"}} if custom else {}),
        },
        config_snapshot={
            "conversion": {
                "ocr_output": {
                    "show_blockquote_title": True,
                    "blockquote_title_override_by_locale": {"de_DE": "Erkannter Text"},
                }
            }
        },
    )
    result = round_trip_runtime.execute(request)
    assert result.success, result.error
    [sidecar] = [item for item in result.artifacts if item.metadata.get("ocr") is True]
    text = Path(sidecar.staging_path).read_text(encoding="utf8")
    key = "Eigener Titel" if custom else "Titel"
    assert f"\n{key}:" in text
    assert "\ntitle:" not in text
    assert "> **Erkannter Text**\n>\n> hello" in text
