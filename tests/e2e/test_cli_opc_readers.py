"""Public CLI consumers use the same OPC identity as file admission."""

from __future__ import annotations

import json
import os
from pathlib import Path

import pytest
from docx import Document
from tests.support.cli import bundle_cli_command
from tests.support.opc import create_office_package, vary_relationship_case, witness_png
from tests.support.subprocess_runner import run_subprocess

pytestmark = [pytest.mark.e2e, pytest.mark.pr_gate, pytest.mark.release_gate]


def _environment(root: Path) -> dict[str, str]:
    environment = os.environ.copy()
    environment.update(
        {
            "DOCWEN_DATA_DIR": str(root / "profile"),
            "DOCWEN_CONFIG_DIR": str(root / "config"),
            "DOCWEN_LOG_DIR": str(root / "logs"),
            "DOCWEN_RUNTIME_ROOT": str(root / "runtime"),
            "PYTHONIOENCODING": "utf-8",
        }
    )
    return environment


@pytest.mark.parametrize("kind", ["docx", "pptx"])
@pytest.mark.parametrize("varied_case", [False, True])
def test_cli_opc_case_references_keep_content_and_image(tmp_path: Path, kind: str, varied_case: bool) -> None:
    source = tmp_path / f"input.{kind}"
    create_office_package(source, kind)
    if varied_case:
        vary_relationship_case(source)
    before = source.read_bytes()
    result = run_subprocess(
        [
            *bundle_cli_command(),
            "convert",
            str(source),
            "--to",
            "md",
            "--extract-img",
            "--image-mode",
            "file",
            "--output-dir",
            str(tmp_path / "output"),
            "--json",
        ],
        env=_environment(tmp_path),
        timeout=120,
    )
    assert result.returncode == 0, result.stdout + result.stderr
    payload = json.loads(result.stdout)
    assert payload["success"] is True
    paths = [Path(item["path"]) for item in payload["data"]["artifacts"]]
    markdown = next(path for path in paths if path.suffix == ".md").read_text(encoding="utf-8")
    if kind == "docx":
        assert "OPC TITLE WITNESS" in markdown
        assert "OPC BODY WITNESS １" in markdown
    else:
        assert markdown.index("OPC SLIDE 1 WITNESS") < markdown.index("OPC SLIDE 2 WITNESS")
    images = [path for path in paths if path.suffix == ".png"]
    assert images
    assert all(path.read_bytes() == witness_png() for path in images)
    assert source.read_bytes() == before


def test_cli_case_equivalent_docx_proofread_preserves_old_comment(tmp_path: Path) -> None:
    source = tmp_path / "input.docx"
    create_office_package(source, "docx")
    vary_relationship_case(source)
    before = source.read_bytes()
    output = tmp_path / "checked.docx"
    result = run_subprocess(
        [*bundle_cli_command(), "validate", str(source), "--check", "symbol", "--report", str(output), "--json"],
        env=_environment(tmp_path),
        timeout=120,
    )
    assert result.returncode == 0, result.stdout + result.stderr
    assert json.loads(result.stdout)["success"] is True
    document = Document(output)
    comments = [comment.text for comment in document.comments]
    assert "EXISTING COMMENT WITNESS" in comments
    assert len(comments) == 2
    assert document.paragraphs[1].text == "OPC BODY WITNESS １"
    assert source.read_bytes() == before
