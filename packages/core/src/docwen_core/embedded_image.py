"""Validate embedded media bytes independently of filesystem and output policy."""

from __future__ import annotations

import warnings
from collections.abc import Callable
from io import BytesIO
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from PIL.Image import Image as RasterImage

_RASTER_FORMATS = {
    "image/png": "PNG",
    "image/jpeg": "JPEG",
    "image/gif": "GIF",
    "image/bmp": "BMP",
    "image/webp": "WEBP",
    "image/tiff": "TIFF",
}
MAX_EMBEDDED_FRAMES = 1000


class EmbeddedImageError(ValueError):
    """The embedded bytes cannot be used as the declared media type."""


def load_embedded_frames(image: RasterImage, *, check: Callable[[], None] | None = None) -> None:
    """Decode a verified raster within the shared frame and cumulative pixel limits."""
    from PIL import Image, ImageSequence

    pixels = 0
    for index, frame in enumerate(ImageSequence.Iterator(image)):
        if check:
            check()
        if index >= MAX_EMBEDDED_FRAMES:
            raise EmbeddedImageError(f"exceeds {MAX_EMBEDDED_FRAMES} decoded frames")
        pixels += frame.width * frame.height
        if Image.MAX_IMAGE_PIXELS is not None and pixels > Image.MAX_IMAGE_PIXELS:
            raise EmbeddedImageError(f"exceeds {Image.MAX_IMAGE_PIXELS} decoded pixels")
        frame.load()


def verify_embedded_image(content: bytes, media_type: str, *, check: Callable[[], None] | None = None) -> None:
    """Check a complete image with bounded decoding. Never resolve SVG resources."""
    if check:
        check()
    if media_type == "image/svg+xml":
        from lxml import etree

        try:
            root = etree.fromstring(
                content,
                parser=etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True, huge_tree=False),
            )
        except (etree.XMLSyntaxError, ValueError) as exc:
            raise EmbeddedImageError("is not a complete SVG image") from exc
        if root.tag not in {"{http://www.w3.org/2000/svg}svg", "svg"} or any(
            isinstance(node, etree._Entity) for node in root.iter()
        ):
            raise EmbeddedImageError("is not an SVG document with self-contained XML")
        return

    from PIL import Image

    expected = _RASTER_FORMATS.get(media_type)
    if not expected:
        raise EmbeddedImageError("has an unsupported raster media type")
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("error", Image.DecompressionBombWarning)
            with Image.open(BytesIO(content), formats=[expected]) as image:
                if image.format != expected or image.width < 1 or image.height < 1:
                    raise EmbeddedImageError("bytes do not match the declared raster media type")
                image.verify()
            with Image.open(BytesIO(content), formats=[expected]) as image:
                load_embedded_frames(image, check=check)
    except EmbeddedImageError:
        raise
    except (Image.DecompressionBombError, Image.DecompressionBombWarning, OSError, SyntaxError, ValueError) as exc:
        raise EmbeddedImageError("is not a complete safe raster image") from exc
