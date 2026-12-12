"""Cancel registered markup conversions without reporting corrupt source files."""

from __future__ import annotations

import base64
import hashlib
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from io import BytesIO
from pathlib import Path

import pytest
from PIL import Image

from docwen_core.models.task import TaskEvent

from ._input_routes_support import _run_request
from ._input_routes_support import pipeline as pipeline

pytestmark = [pytest.mark.integration, pytest.mark.pr_gate, pytest.mark.release_gate]


def _write_source(path: Path, source_format: str) -> bytes:
    image = BytesIO()
    Image.new("RGB", (3, 2), (17, 41, 83)).save(image, format="PNG")
    image_bytes = image.getvalue()
    encoded = base64.b64encode(image_bytes).decode("ascii")
    if source_format == "enex":
        digest = hashlib.md5(image_bytes).hexdigest()
        path.write_text(
            '<?xml version="1.0" encoding="utf-8"?><en-export>'
            "<note><title>First witness</title><content><![CDATA[<en-note>"
            f'<p>First body</p><en-media type="image/png" hash="{digest}"/>'
            '</en-note>]]></content><resource><data encoding="base64">'
            f"{encoded}</data><mime>image/png</mime>"
            "<resource-attributes><file-name>image.png</file-name></resource-attributes></resource></note>"
            "<note><title>Second witness</title><content><![CDATA[<en-note>Second body</en-note>]]></content></note>"
            "<note><title>Third witness</title><content><![CDATA[<en-note>Third body</en-note>]]></content></note>"
            "</en-export>",
            encoding="utf-8",
        )
    elif source_format in {"mhtml", "mht"}:
        message = MIMEMultipart("related")
        html = MIMEText(
            '<html><body><p>First witness</p><img src="cid:image"/><p>Second witness</p></body></html>',
            "html",
            "utf-8",
        )
        html["Content-Location"] = "https://example.invalid/document.html"
        message.attach(html)
        image_part = MIMEImage(image_bytes, _subtype="png")
        image_part["Content-ID"] = "<image>"
        image_part["Content-Location"] = "https://example.invalid/image.png"
        message.attach(image_part)
        path.write_bytes(message.as_bytes())
    else:
        path.write_text(
            "<html><body><p>First witness</p>"
            f'<img src="data:image/png;base64,{encoded}"/>'
            "<p>Second witness</p></body></html>",
            encoding="utf-8",
        )
    return image_bytes


@pytest.mark.parametrize(
    ("source_format", "cancel_at"),
    [
        ("html", "before_start"),
        ("html", "Parsing input..."),
        ("htm", "Parsing input..."),
        ("mhtml", "Parsing input..."),
        ("mht", "Parsing input..."),
        ("enex", "before_start"),
        ("enex", "Parsing ENEX structure..."),
        ("enex", "Processing note 2/3..."),
    ],
)
def test_markup_cancellation_retains_diagnostics_and_allows_retry(pipeline, tmp_path, source_format, cancel_at):
    _plugin, manager, workspace = pipeline
    source = tmp_path / f"source.{source_format}"
    image_bytes = _write_source(source, source_format)
    source_bytes = source.read_bytes()
    output = tmp_path / "output"
    events: list[TaskEvent] = []
    acknowledged: list[bool] = []
    staged_images: list[Path] = []
    if cancel_at == "before_start":
        acknowledged.append(manager.cancel("markup-route-test"))

    def on_event(event: TaskEvent) -> None:
        events.append(event)
        if event.event_type == "task_progress" and event.payload.get("message") == cancel_at:
            staged_images.extend(Path(workspace.root_dir).rglob("*.png"))
            acknowledged.append(manager.cancel(event.task_id))

    result = _run_request(manager, source, source_format, output, _on_event=on_event, image_mode="file")

    assert acknowledged == [True]
    assert not result.success
    assert result.error is not None and result.error.error_type == "cancelled"
    assert not [item for item in result.diagnostics if item.level == "error"]
    assert [
        event.event_type for event in events if event.event_type in {"task_cancelled", "task_failed", "task_completed"}
    ] == ["task_cancelled"]
    assert not [event for event in events if event.event_type == "artifact_ready"]
    assert result.artifacts == []
    assert len(staged_images) == (1 if cancel_at == "Processing note 2/3..." else 0)
    assert not [path for path in output.rglob("*") if path.is_file()]
    assert not [path for path in Path(workspace.root_dir).rglob("*") if path.is_file()]
    assert source.read_bytes() == source_bytes

    retried = _run_request(manager, source, source_format, output, image_mode="file")
    assert retried.success, retried.error
    primary = next(artifact for artifact in retried.artifacts if artifact.is_primary)
    markdown = Path(primary.staging_path).read_text(encoding="utf-8")
    assert markdown.index("First witness") < markdown.index("Second witness")
    images = [artifact for artifact in retried.artifacts if artifact.kind == "image"]
    assert len(images) == 1
    assert Path(images[0].staging_path).read_bytes() == image_bytes
    assert images[0].suggested_name in markdown
    assert source.read_bytes() == source_bytes
    assert not [path for path in Path(workspace.root_dir).rglob("*") if path.is_file()]


@pytest.mark.parametrize("source_format", ["enex", "mhtml"])
def test_malformed_markup_remains_a_parse_failure(pipeline, tmp_path, source_format):
    _plugin, manager, workspace = pipeline
    source = tmp_path / f"malformed.{source_format}"
    source.write_bytes(b"<en-export><note>" if source_format == "enex" else b"MIME-Version: 1.0\n\n")
    source_bytes = source.read_bytes()
    events: list[TaskEvent] = []
    output = tmp_path / "output"

    result = _run_request(manager, source, source_format, output, _on_event=events.append)

    expected_code = "ENEX2MD-PARSE-ERROR" if source_format == "enex" else "HTML2MD-PARSE-ERROR"
    assert not result.success
    assert result.error is not None and result.error.error_type == "conversion_failed"
    assert result.error.diagnostic_code == expected_code
    assert [(item.level, item.code) for item in result.diagnostics] == [("error", expected_code)]
    assert [
        event.event_type for event in events if event.event_type in {"task_failed", "task_cancelled", "task_completed"}
    ] == ["task_failed"]
    assert result.artifacts == []
    assert not [path for path in output.rglob("*") if path.is_file()]
    assert not [path for path in Path(workspace.root_dir).rglob("*") if path.is_file()]
    assert source.read_bytes() == source_bytes
