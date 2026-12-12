"""Multi-output runtime conversions must reach both batch and interactive results."""

import json
from dataclasses import replace
from pathlib import Path
from typing import Any

import fitz
import pytest
from openpyxl import Workbook

from docwen_cli.presenters.json_presenter import JsonPresenter
from docwen_core.models.file_ref import FileRef
from docwen_core.models.request import ConversionRequest, OutputPolicy
from docwen_gui.view_models.output_files import result_output_paths
from docwen_runtime.output.finalizer import OutputFinalizer

pytestmark = pytest.mark.integration


@pytest.mark.parametrize("target", ["csv", "tsv", "png"])
def test_all_sheet_and_page_outputs_survive_batch_projection(
    tmp_path: Path, round_trip_runtime: Any, capsys: pytest.CaptureFixture[str], target: str
) -> None:
    if target == "png":
        source = tmp_path / "pages.pdf"
        with fitz.open() as doc:
            for text in ("First", "Second"):
                doc.new_page(width=96, height=72).insert_text((8, 24), text)
            doc.save(str(source))
        source_format, category = "pdf", "layout"
    else:
        source = tmp_path / "sheets.xlsx"
        workbook = Workbook()
        first = workbook.active
        assert first is not None
        first["A1"] = "First"
        workbook.create_sheet("Second")["A1"] = "Second"
        workbook.save(source)
        source_format, category = "xlsx", "spreadsheet"
    result = round_trip_runtime.execute(
        ConversionRequest(
            request_id=f"multi-{target}",
            input_refs=[FileRef(str(source), source_format, category, source.stat().st_size)],
            target_format=target,
            output_policy=OutputPolicy(output_dir=str(tmp_path / "output")),
        )
    )
    assert result.success, result.error
    primary, secondary = result.artifacts
    assert primary.is_primary and not secondary.is_primary
    if target == "png":
        assert secondary.kind == "image" and secondary.metadata["page"] == 2
    else:
        assert secondary.kind == "auxiliary" and secondary.metadata["sheet_index"] == 1
        assert secondary.metadata["sheet_count"] == 2

    # A second placement with a missing first source must only expose the surviving file.
    staged = tmp_path / secondary.suggested_name
    staged.write_bytes(Path(secondary.staging_path).read_bytes())
    partial = OutputFinalizer().finalize(
        task_id=f"partial-{target}",
        artifacts=[
            replace(primary, staging_path=str(tmp_path / "missing")),
            replace(secondary, staging_path=str(staged)),
        ],
        policy=OutputPolicy(output_dir=str(tmp_path / "partial")),
    )
    assert not partial.success and partial.error and partial.error.diagnostic_code == "FINALIZER_PARTIAL"
    JsonPresenter().present_batch([result, partial], command="batch convert")
    payload = json.loads(capsys.readouterr().out)["data"]
    assert (payload["succeeded"], payload["failed"]) == (1, 1)
    for item, outcome in zip(payload["results"], (result, partial), strict=True):
        JsonPresenter().present_single(outcome)
        single = json.loads(capsys.readouterr().out)["data"]
        assert item["success"] == outcome.success
        assert item["artifacts"] == single["artifacts"]
        paths = tuple(artifact["path"] for artifact in item["artifacts"])
        assert len(paths) == (2 if outcome.success else 1)
        assert item["output"] == single["output"] == paths[0]
        assert result_output_paths(outcome, existing_only=True) == paths
