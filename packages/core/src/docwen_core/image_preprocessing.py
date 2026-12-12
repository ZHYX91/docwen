"""Shared HEIC/HEIF decoding and PNG export for image consumers."""

from __future__ import annotations

from pathlib import Path
from typing import TYPE_CHECKING, Any

from docwen_core.paths import input_stem

if TYPE_CHECKING:
    from PIL import Image

    from docwen_core.models.result import ConversionResult

HEIC_INPUT_FORMATS = ("heic", "heif")


def png_image(img: Image.Image) -> Image.Image:
    """Return an owned copy with a PNG-compatible pixel mode."""
    if img.mode == "I":
        # PNG has at most 16-bit integer samples. Pillow <13 implicitly
        # clipped this export to 0..65535; make that conversion explicit.
        return img.convert("I;16")
    if img.mode in ("P", "LA", "PA", "La", "RGBa"):
        return img.convert("RGBA")
    if img.mode not in ("1", "L", "I;16", "RGB", "RGBA"):
        return img.convert("RGB")
    return img.copy()


def png_save_params() -> dict[str, Any]:
    return {"format": "PNG", "compress_level": 9, "optimize": True}


def is_heic_format(source_format: str) -> bool:
    return source_format.lower().lstrip(".") in HEIC_INPUT_FORMATS


def register_heic_decoder() -> None:
    """Enable HEIC decoding before any route opens admitted HEIC inputs."""
    try:
        from pillow_heif import register_heif_opener
    except ImportError as exc:
        raise RuntimeError("HEIC/HEIF conversion requires the optional pillow-heif dependency.") from exc

    register_heif_opener()


def preconvert_heic_to_png(input_path: str, staging_dir: str) -> str:
    """Convert HEIC/HEIF input to a PNG intermediate in the plugin workspace."""
    from PIL import Image

    register_heic_decoder()
    output_path = Path(staging_dir) / f"{input_stem(input_path)}.png"
    counter = 1
    while output_path.exists():
        output_path = Path(staging_dir) / f"{input_stem(input_path)}_{counter}.png"
        counter += 1
    output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        with Image.open(input_path) as img:
            converted = png_image(img)
            try:
                converted.save(output_path, **png_save_params())
            finally:
                converted.close()
    except Exception as exc:
        raise RuntimeError("HEIC/HEIF preprocessing failed.") from exc
    return str(output_path)


def heic_preprocessing_failure(task_id: str, exc: RuntimeError) -> ConversionResult:
    """Report decoder failures consistently without exposing private paths."""
    from docwen_core.models.result import ConversionDiagnostic, ConversionErrorInfo, ConversionResult

    missing = isinstance(exc.__cause__, ImportError)
    error_type = "dependency_missing" if missing else "conversion_failed"
    code = "IMG-HEIC-DEPENDENCY-MISSING" if missing else "IMG-HEIC-PREPROCESS-ERROR"
    message = "Required HEIC/HEIF image support is unavailable." if missing else "HEIC/HEIF preprocessing failed."
    return ConversionResult(
        task_id=task_id,
        success=False,
        error=ConversionErrorInfo(error_type=error_type, message=message, diagnostic_code=code),
        diagnostics=[ConversionDiagnostic(level="error", message=message, code=code)],
    )
