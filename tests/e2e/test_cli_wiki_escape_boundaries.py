"""Escaped Wiki punctuation retains its meaning through the public CLI."""

from __future__ import annotations

import json
import os
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from tests.support.cli import bundle_cli_command
from tests.support.subprocess_runner import run_subprocess

pytestmark = [pytest.mark.e2e, pytest.mark.pr_gate, pytest.mark.release_gate]


def test_cli_wiki_escape_parity_keeps_navigation_and_literal_brackets(tmp_path: Path) -> None:
    source = tmp_path / "source.md"
    content = "\n\n".join(
        [
            "Plain: [[Note]]",
            r"Escaped one: \![[Note]]",
            r"Escaped three: \\\![[Note]]",
            r"Even two embed: \\![[Note]]",
            "Real embed: ![[Note]]",
            r"Escaped bracket: \[[Note]]",
            "Code: `![[Note]]`",
        ]
    )
    source.write_text(content, encoding="utf-8")
    target = tmp_path / "Note.md"
    target.write_text("EMBEDDED SENTINEL\n", encoding="utf-8")
    original = {path: path.read_bytes() for path in (source, target)}
    output = tmp_path / "result.docx"
    environment = os.environ.copy()
    environment.update(
        {
            "DOCWEN_DATA_DIR": str(tmp_path / "data"),
            "DOCWEN_CONFIG_DIR": str(tmp_path / "config"),
            "DOCWEN_LOG_DIR": str(tmp_path / "logs"),
            "DOCWEN_RUNTIME_ROOT": str(tmp_path / "runtime"),
            "PYTHONIOENCODING": "utf-8",
        }
    )
    result = run_subprocess(
        [*bundle_cli_command(), "convert", str(source), "--to", "docx", "--output", str(output), "--json"],
        env=environment,
        timeout=120,
    )
    assert result.returncode == 0, result.stdout + result.stderr
    assert json.loads(result.stdout)["success"] is True
    document = Document(output)
    paragraphs = [paragraph.text for paragraph in document.paragraphs]
    assert paragraphs[:-1] == [
        "Plain: Note",
        "Escaped one: !Note",
        r"Escaped three: \!Note",
        r"Even two embed: \EMBEDDED SENTINEL",
        "Real embed: EMBEDDED SENTINEL",
        "Escaped bracket: [[Note]]",
    ]
    # Code presentation has its own policy; it must never expand or link this token.
    assert "![[Note]]" in paragraphs[-1] and "EMBEDDED SENTINEL" not in paragraphs[-1]
    links = list(document.element.body.iter(qn("w:hyperlink")))
    assert len(links) == 3
    assert all(document.part.rels[link.get(qn("r:id"))].target_ref == target.resolve().as_uri() for link in links)
    assert all(path.read_bytes() == before for path, before in original.items())
