"""Cancellation through real runtime events preserves its terminal meaning."""

from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from docwen_core.models.task import TaskEvent

from ._presentation_to_md_support import _run_request
from ._presentation_to_md_support import pipeline as pipeline

pytestmark = pytest.mark.contract


@pytest.fixture
def presentation_with_staged_image(tmp_path: Path) -> tuple[Path, bytes]:
    image = tmp_path / "image.png"
    Image.new("RGB", (3, 2), (17, 41, 83)).save(image)
    presentation = Presentation()
    for title in ("First slide witness", "Second slide witness", "Third slide witness"):
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = title
    presentation.slides[0].shapes.add_picture(str(image), Inches(1), Inches(2))
    source = tmp_path / "cancel-source.pptx"
    presentation.save(str(source))
    return source, image.read_bytes()


@pytest.mark.parametrize("cancel_at", ["before_start", "Parsing PPTX slides...", "Processing slide 2/3"])
def test_pptx_cancellation_cleans_staging_and_allows_retry(
    pipeline, presentation_with_staged_image: tuple[Path, bytes], tmp_path: Path, cancel_at: str
) -> None:
    """A user cancellation is never a parse failure, even after an image is staged."""
    _plugin, manager, workspace = pipeline
    source, image_bytes = presentation_with_staged_image
    before = source.read_bytes()
    output = tmp_path / "cancel-output"
    events: list[TaskEvent] = []
    acknowledged: list[bool] = []
    staged_images: list[Path] = []

    if cancel_at == "before_start":
        acknowledged.append(manager.cancel("pres-route-test"))

    def on_event(event: TaskEvent) -> None:
        events.append(event)
        if event.event_type == "task_progress" and event.payload.get("message") == cancel_at:
            staged_images.extend(Path(workspace.root_dir).rglob("*.png"))
            acknowledged.append(manager.cancel(event.task_id))

    result = _run_request(manager, source, "pptx", output, on_event=on_event, image_mode="file")

    assert acknowledged == [True]
    assert not result.success
    assert result.error is not None and result.error.error_type == "cancelled"
    assert result.artifacts == []
    assert not [diagnostic for diagnostic in result.diagnostics if diagnostic.level == "error"]
    terminal_events = [
        event.event_type for event in events if event.event_type in {"task_cancelled", "task_failed", "task_completed"}
    ]
    assert terminal_events == ["task_cancelled"]
    assert not [event for event in events if event.event_type == "artifact_ready"]
    assert not [path for path in output.rglob("*") if path.is_file()]
    assert not [path for path in Path(workspace.root_dir).rglob("*") if path.is_file()]
    assert len(staged_images) == (1 if cancel_at == "Processing slide 2/3" else 0)
    assert source.read_bytes() == before

    # Reuse the same public task ID: no cancellation token or partial resource
    # from the cancelled attempt may leak into the next conversion.
    retried = _run_request(manager, source, "pptx", output, image_mode="file")
    assert retried.success
    primary = next(artifact for artifact in retried.artifacts if artifact.is_primary)
    markdown = Path(primary.staging_path).read_text(encoding="utf-8")
    assert (
        markdown.index("First slide witness")
        < markdown.index("Second slide witness")
        < markdown.index("Third slide witness")
    )
    images = [artifact for artifact in retried.artifacts if artifact.kind == "image"]
    assert len(images) == 1
    assert Path(images[0].staging_path).read_bytes() == image_bytes
    assert images[0].suggested_name in markdown
    assert not [path for path in Path(workspace.root_dir).rglob("*") if path.is_file()]
    assert source.read_bytes() == before


def test_malformed_pptx_remains_a_parse_failure(
    pipeline, presentation_with_staged_image: tuple[Path, bytes], tmp_path: Path
) -> None:
    """A real malformed slide is not reclassified as a user cancellation."""
    _plugin, manager, workspace = pipeline
    source, _image = presentation_with_staged_image
    broken = tmp_path / "broken-slide.pptx"
    with ZipFile(source) as original, ZipFile(broken, "w") as package:
        for member in original.infolist():
            payload = b"<invalid>" if member.filename == "ppt/slides/slide1.xml" else original.read(member)
            package.writestr(member, payload)
    before = broken.read_bytes()
    output = tmp_path / "broken-output"
    events: list[TaskEvent] = []

    result = _run_request(manager, broken, "pptx", output, on_event=events.append)

    assert not result.success
    assert result.error is not None and result.error.error_type == "conversion_failed"
    assert result.error.diagnostic_code == "PPTX2MD-PARSE-ERROR"
    assert [(item.level, item.code) for item in result.diagnostics] == [("error", "PPTX2MD-PARSE-ERROR")]
    assert [
        event.event_type for event in events if event.event_type in {"task_failed", "task_cancelled", "task_completed"}
    ] == ["task_failed"]
    assert result.artifacts == []
    assert not [path for path in output.rglob("*") if path.is_file()]
    assert not [path for path in Path(workspace.root_dir).rglob("*") if path.is_file()]
    assert broken.read_bytes() == before
