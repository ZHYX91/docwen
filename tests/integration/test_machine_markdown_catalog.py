"""Both Markdown operations must be wired together and remain invisible to 2.0."""

from __future__ import annotations

import io
import json
from pathlib import Path

import pytest

from docwen_bundle.machine_factory import create_machine_server
from docwen_cli.machine.contracts import MachineContractValidator
from docwen_cli.machine.framing import FrameWriter, read_frame

pytestmark = pytest.mark.integration


@pytest.mark.parametrize("minor", [0, 1])
def test_markdown_capability_visibility_in_composed_machine(minor: int) -> None:
    incoming = io.BytesIO()
    writer = FrameWriter(incoming)
    writer.write(
        {
            "jsonrpc": "2.0",
            "method": "initialize",
            "id": 1,
            "params": {
                "protocol": {"name": "docwen.machine", "major": 2, "minor": minor},
                "client": {"name": "catalog", "version": "1.0.0"},
                "features": {"progress": True, "cancellation": True},
            },
        }
    )
    writer.write({"jsonrpc": "2.0", "method": "capability/list", "id": 2, "params": {}})
    incoming.seek(0)
    outgoing = io.BytesIO()
    assert create_machine_server(reader=incoming, writer=outgoing).run() == 0
    outgoing.seek(0)
    hello = read_frame(outgoing)
    catalog = read_frame(outgoing)
    assert hello and catalog and read_frame(outgoing) is None
    validator = MachineContractValidator()
    validator.validate_message(hello)
    validator.validate_message(catalog)
    assert hello["result"]["protocol"]["minor"] == minor
    items = {item["capability_id"]: item for item in catalog["result"]["capabilities"]}
    fixture = Path(__file__).resolve().parents[2] / "contracts/fixtures/valid/machine.markdown-bound.response.json"
    reference = json.loads(fixture.read_bytes())["result"]["capabilities"]
    expected = {item["capability_id"]: item for item in reference}
    assert set(expected) == {"analyze.markdown_source.resources", "convert.markdown_bound.to_docx"}
    assert "convert.markdown.to_docx" in items
    for name in ("analyze.markdown_source.resources", "convert.markdown_bound.to_docx"):
        if minor:
            assert items[name]["availability"] != "unavailable"
            for key in ("operation", "input_shape", "output_media_types", "output_shape", "options_schema"):
                assert items[name][key] == expected[name][key]
            assert [entry["code"] for entry in items[name]["limitations"]] == [
                entry["code"] for entry in expected[name]["limitations"]
            ]
        else:
            assert name not in items
