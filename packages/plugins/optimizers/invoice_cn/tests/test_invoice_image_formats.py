"""Image invoices exercise the actual decoder and typed OCR entry point."""

from pathlib import Path

import pytest
from PIL import Image

from docwen_core.text import ocr
from docwen_plugin_optimizer_invoice_cn.plugin import InvoicePlugin

from ._invoice_conversions_support import _build_fake_context

pytestmark = pytest.mark.integration


@pytest.mark.parametrize(
    ("source_format", "codec"),
    [
        ("heic", "HEIF"),
        ("heif", "HEIF"),
        ("png", "PNG"),
        ("jpg", "JPEG"),
        ("jpeg", "JPEG"),
        ("gif", "GIF"),
        ("bmp", "BMP"),
        ("tiff", "TIFF"),
        ("tif", "TIFF"),
        ("webp", "WEBP"),
    ],
)
def test_image_invoice_delivers_ocr_rows_and_preserves_native_identity(tmp_path, monkeypatch, source_format, codec):
    if codec == "HEIF":
        pytest.importorskip("pillow_heif").register_heif_opener()
    source = tmp_path / f"invoice.{source_format}"
    with Image.new("RGB", (32, 24), "red") as image:
        image.save(source, format=codec)
    original = source.read_bytes()
    staging = tmp_path / "stage"
    staging.mkdir()
    calls = []

    def recognize(path):
        with Image.open(path) as opened:
            opened.load()
            calls.append((Path(path), opened.format, opened.size))
        cells = ["项目名称", "*测试商品一", "件", "2", "100.00", "200.00", "13%", "26.00", "合计"]
        return [(cell, 0.98) for cell in cells], None

    monkeypatch.setattr(ocr, "_get_ocr_slot", lambda *args, **kwargs: ocr._OcrEngineSlot(recognize))
    context = _build_fake_context(str(source), str(staging), "md", action_name="invoice_cn")
    result = InvoicePlugin().convert(context)
    assert result.success, result.error
    [(path, fmt, size)] = calls
    assert size == (32, 24)
    if codec == "HEIF":
        assert fmt == "PNG" and path.is_relative_to(staging) and not path.exists()
    else:
        assert path == source and fmt == codec
    [artifact] = result.artifacts
    assert list(staging.iterdir()) == [Path(artifact.staging_path)]
    assert artifact.metadata["source_format"] == source_format
    assert artifact.metadata["row_count"] == 1
    assert "测试商品一" in Path(artifact.staging_path).read_text(encoding="utf8")
    assert any(item.code == "INVOICE-OCR-OK" for item in result.diagnostics)
    assert source.read_bytes() == original


@pytest.mark.parametrize("missing", [True, False])
def test_heif_preprocessing_failure_never_delivers_an_empty_invoice(tmp_path, monkeypatch, missing):
    import sys

    if missing:
        monkeypatch.setitem(sys.modules, "pillow_heif", None)
    else:
        pytest.importorskip("pillow_heif")
    source = tmp_path / "invoice.heic"
    source.write_bytes(b"invalid")
    staging = tmp_path / "stage"
    staging.mkdir()
    context = _build_fake_context(str(source), str(staging), "md", action_name="invoice_cn")
    result = InvoicePlugin().convert(context)
    assert not result.success and not result.artifacts and result.error
    assert result.error.diagnostic_code == ("IMG-HEIC-DEPENDENCY-MISSING" if missing else "IMG-HEIC-PREPROCESS-ERROR")
    assert not list(staging.iterdir())
    assert source.read_bytes() == b"invalid"
