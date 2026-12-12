"""Embedded byte validation stays independent from Markdown and host paths."""

from __future__ import annotations

from io import BytesIO

import pytest
from PIL import Image

from docwen_core import embedded_image
from docwen_core.embedded_image import EmbeddedImageError, verify_embedded_image
from docwen_core.errors import CancellationRequested

pytestmark = pytest.mark.unit


@pytest.mark.parametrize(
    "fmt,mime",
    [
        ("PNG", "image/png"),
        ("JPEG", "image/jpeg"),
        ("TIFF", "image/tiff"),
        ("GIF", "image/gif"),
        ("BMP", "image/bmp"),
        ("WEBP", "image/webp"),
    ],
)
def test_raster_must_match_declared_type_and_decode(fmt, mime):
    stream = BytesIO()
    Image.new("RGB", (8, 6)).save(stream, format=fmt)
    payload = stream.getvalue()
    verify_embedded_image(payload, mime)
    with pytest.raises(EmbeddedImageError):
        verify_embedded_image(payload, "image/png" if fmt != "PNG" else "image/jpeg")
    with pytest.raises(EmbeddedImageError):
        verify_embedded_image(payload[:-8] if fmt == "TIFF" else payload[:12], mime)


def test_frame_limit_and_cancellation_are_checked_before_loading_each_frame(monkeypatch):
    stream = BytesIO()
    Image.new("RGB", (3, 3)).save(stream, format="TIFF", save_all=True, append_images=[Image.new("RGB", (3, 3), "red")])
    data = stream.getvalue()
    monkeypatch.setattr(embedded_image, "MAX_EMBEDDED_FRAMES", 1)
    with pytest.raises(EmbeddedImageError, match="frames"):
        verify_embedded_image(data, "image/tiff")
    calls = 0

    def check():
        nonlocal calls
        calls += 1
        if calls == 3:
            raise CancellationRequested()

    with pytest.raises(CancellationRequested):
        verify_embedded_image(data, "image/tiff", check=check)


def test_svg_is_checked_as_xml_without_required_rasterization():
    verify_embedded_image(b'<svg xmlns="http://www.w3.org/2000/svg"><path d="M0 2"/></svg>', "image/svg+xml")
    for data in (b"<text/>", b"<svg>", b'<!DOCTYPE svg [<!ENTITY label "a">]><svg>&label;</svg>'):
        with pytest.raises(EmbeddedImageError):
            verify_embedded_image(data, "image/svg+xml")
