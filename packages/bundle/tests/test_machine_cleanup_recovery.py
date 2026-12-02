"""A discovery process must not consume a retired-profile recovery notice."""

from __future__ import annotations

import hashlib
import os
import subprocess
import sys
from pathlib import Path
from typing import BinaryIO, cast

import pytest
from docx import Document
from tools.validate_contracts import validate_trace

from docwen_cli.machine.framing import FrameWriter, read_frame
from docwen_runtime.config.loader import ConfigLoader

pytestmark = [pytest.mark.e2e, pytest.mark.pr_gate]

_RECOVERY_CODE = "CONFIG-HEADING-CLEANUP-RECOVERY"


def _session(root: Path, user_dir: Path, *, source: Path | None = None, output: Path | None = None):
    environment = dict(os.environ)
    environment.update(
        DOCWEN_CONFIG_DIR=str(user_dir),
        DOCWEN_DATA_DIR=str(root / "data"),
        DOCWEN_RUNTIME_ROOT=str(root / "runtime"),
    )
    process = subprocess.Popen(
        [
            sys.executable,
            "-c",
            "from docwen_bundle.cli_entry import main; raise SystemExit(main(['serve', '--stdio']))",
        ],
        env=environment,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    assert process.stdin is not None and process.stdout is not None and process.stderr is not None
    writer = FrameWriter(cast(BinaryIO, process.stdin))
    trace = []

    def exchange(number, method, params):
        request = {"jsonrpc": "2.0", "id": number, "method": method, "params": params}
        trace.append(request)
        writer.write(request)
        response = read_frame(cast(BinaryIO, process.stdout))
        assert response is not None and response.get("id") == number
        trace.append(response)
        return response

    try:
        initialized = exchange(
            1,
            "initialize",
            {
                "protocol": {"name": "docwen.machine", "major": 2, "minor": 0},
                "client": {"name": "cleanup-recovery-test", "version": "1"},
                "features": {"progress": True, "cancellation": True},
            },
        )
        assert "result" in initialized
        health = exchange(2, "health/check", {})
        assert health["result"]["all_ok"] is True
        if source is not None:
            assert output is not None
            output.mkdir()
            data = source.read_bytes()
            plan = exchange(
                3,
                "task/plan",
                {
                    "capability_id": "convert.markdown_source.to_docx",
                    "inputs": [
                        {
                            "input_id": "source",
                            "kind": "document",
                            "role": "source",
                            "logical_path": source.name,
                            "locator": {"kind": "local_path", "path": str(source)},
                            "media_type": "text/markdown",
                            "size_bytes": len(data),
                            "sha256": hashlib.sha256(data).hexdigest(),
                        }
                    ],
                    "output": {
                        "staging_root": {"kind": "local_path", "path": str(output)},
                        "staging_policy": "require_empty",
                    },
                    "options": {},
                },
            )
            assert "result" in plan, plan
            exchange(4, "task/execute", {"plan_id": plan["result"]["plan_id"]})
            while True:
                message = read_frame(cast(BinaryIO, process.stdout))
                assert message is not None
                trace.append(message)
                if message.get("method") in {"task/completed", "task/failed", "task/cancelled"}:
                    assert message["method"] == "task/completed", message
                    break
        validate_trace(trace, requires_terminal=source is not None)
    finally:
        process.stdin.close()
        try:
            process.wait(timeout=30)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait(timeout=10)
            raise
    stderr = process.stderr.read()
    assert process.returncode == 0, stderr
    return trace, stderr


def test_fresh_conversion_retains_recovery_after_doctor_until_explicit_save(tmp_path: Path) -> None:
    user_dir = tmp_path / "profile" / "configs"
    cleanup = user_dir / "numbering" / "cleanup.toml"
    cleanup.parent.mkdir(parents=True)
    original = b'[[rules]]\nid = "custom"\nenabled = false\npattern = "^KEEP: "\nlevel = 1\n'
    cleanup.write_bytes(original)
    source = tmp_path / "source.md"
    source_bytes = "## テストタイトル\n\n## ①番号\n".encode()
    source.write_bytes(source_bytes)

    _doctor_trace, doctor_stderr = _session(tmp_path, user_dir)
    backups = list(cleanup.parent.glob("cleanup.toml.bak_schema_failed_*"))
    assert len(backups) == 1 and backups[0].read_bytes() == original
    assert not cleanup.exists(), "discovery must not backfill an acknowledged default"

    for index in range(2):
        output = tmp_path / f"output-{index}"
        trace, stderr = _session(tmp_path, user_dir, source=source, output=output)
        diagnostics = trace[-1]["params"]["diagnostics"]
        recovery = [item for item in diagnostics if item["code"] == _RECOVERY_CODE]
        assert len(recovery) == 1, diagnostics
        assert recovery[0]["severity"] == "warning"
        assert backups[0].name in recovery[0]["message"]
        assert str(user_dir) not in recovery[0]["message"]
        assert len(recovery[0]["message"]) < 600
        assert stderr == b""
        assert not cleanup.exists(), "conversion must not acknowledge by copying defaults"
        [artifact] = trace[-1]["params"]["bundle"]["artifacts"]
        document = output / artifact["locator"]
        assert hashlib.sha256(document.read_bytes()).hexdigest() == artifact["sha256"]
        assert [p.text for p in Document(document).paragraphs if p.text] == ["テストタイトル", "番号"]

    assert doctor_stderr == b""
    loader = ConfigLoader(user_dir=user_dir)
    assert loader.set_value("numbering.cleanup.settings.include_handwritten", False)
    trace, stderr = _session(tmp_path, user_dir, source=source, output=tmp_path / "acknowledged-output")
    assert not any(item["code"] == _RECOVERY_CODE for item in trace[-1]["params"]["diagnostics"])
    assert stderr == b""
    assert backups[0].read_bytes() == original
    assert list(cleanup.parent.glob("cleanup.toml.bak_schema_failed_*")) == backups
    assert source.read_bytes() == source_bytes
