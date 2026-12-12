"""End-to-end path identity for generated OCR notes and their image files."""

from __future__ import annotations

from pathlib import Path
from urllib.parse import unquote, urlsplit

import pytest

from docwen_core.links import rewrite_markdown_resource_targets
from docwen_core.markdown_utils import format_sanitized_image_link
from docwen_core.models import OutputPolicy
from docwen_core.text.image_markdown import build_image_ocr_sidecar
from docwen_runtime.output.finalizer import OutputFinalizer

from ._document_node_output_support import _artifact

pytestmark = pytest.mark.integration


def _resolve_link(document: Path) -> Path:
    destinations: list[str] = []

    def record(target: str, syntax: str) -> str:
        destinations.append(target)
        return target

    rewrite_markdown_resource_targets(document.read_text(encoding="utf-8"), record)
    (destination,) = destinations
    parsed = urlsplit(destination)
    assert not (parsed.scheme or parsed.netloc or parsed.query or parsed.fragment)
    return (document.parent / unquote(parsed.path)).resolve(strict=True)


@pytest.mark.parametrize("stem", ["Report [1]", "Q#2", "Q%20A", "QA v3", "标题] (x) [a&b"])
@pytest.mark.parametrize("style", ["wiki_embed", "wiki_link", "markdown_link", "markdown_embed"])
def test_delivered_ocr_links_resolve_to_the_declared_files(tmp_path: Path, stem: str, style: str) -> None:
    source = tmp_path / f"{stem}.docx"
    source.write_bytes(b"source")
    main = tmp_path / "main.md"
    note = tmp_path / "note.md"
    image = tmp_path / "image.png"
    image_name = f"{stem}.png"
    note_stem = f"{stem}__img_001_ocr"
    body, link = build_image_ocr_sidecar(
        sidecar_stem=note_stem,
        source_format="docx",
        image_markdown=format_sanitized_image_link(image_name, style),
        ocr_text="hello",
        md_link_style=style,
    )
    main.write_text(link, encoding="utf-8")
    note.write_text(body, encoding="utf-8")
    image.write_bytes(b"png")
    result = OutputFinalizer().finalize(
        "task.ocr",
        [
            _artifact(main, artifact_id="main", suggested_name=f"{stem}.md", media_type="text/markdown", primary=True),
            _artifact(
                note,
                artifact_id="note",
                suggested_name=f"{note_stem}.md",
                media_type="text/markdown",
                metadata={"ocr": True},
            ),
            _artifact(image, artifact_id="image", suggested_name=image_name, media_type="image/png"),
        ],
        OutputPolicy(output_dir=str(tmp_path / "out"), overwrite_mode="error"),
        input_path=str(source),
    )
    assert result.success, result.diagnostics
    paths = {item.artifact_id: Path(item.staging_path).resolve(strict=True) for item in result.artifacts}
    assert _resolve_link(paths["main"]) == paths["note"]
    assert _resolve_link(paths["note"]) == paths["image"]
