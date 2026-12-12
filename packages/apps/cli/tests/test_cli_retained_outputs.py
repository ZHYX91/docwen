"""Partial placement must keep the failed terminal and only the committed paths."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from docwen_application.execution_outcomes import stopped_result
from docwen_cli.commands.convert import _batch_exit_code
from docwen_cli.presenters.json_presenter import JsonPresenter
from docwen_cli.presenters.text_presenter import TextPresenter
from docwen_core.models.artifact import ArtifactManifest
from docwen_core.models.request import OutputPolicy
from docwen_core.models.result import ConversionResult
from docwen_runtime.output.finalizer import OutputFinalizer

pytestmark = pytest.mark.integration


@pytest.mark.parametrize("batch", [True, False])
def test_failed_placement_lists_committed_files_only(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], batch: bool
) -> None:
    output = tmp_path / "output"
    output.mkdir()
    (output / "existing.txt").write_bytes(b"user")
    artifacts = []
    for name in ("existing.txt", "one.txt", "missing.txt", "two.txt"):
        path = tmp_path / name
        if name != "missing.txt":
            path.write_bytes(b"new")
        artifacts.append(ArtifactManifest(name, "primary", str(path), name, is_primary=True))
    result = OutputFinalizer().finalize(
        task_id="partial", artifacts=artifacts, policy=OutputPolicy(output_dir=str(output), overwrite_mode="skip")
    )
    assert not result.success and _batch_exit_code([result]) == 1
    assert (output / "existing.txt").read_bytes() == b"user"
    if batch:
        JsonPresenter().present_batch([result], command="batch convert")
        TextPresenter().present_batch([result])
    else:
        JsonPresenter().present_single(result)
        TextPresenter().present_single(result)
    captured = capsys.readouterr()
    envelope, _ = json.JSONDecoder().raw_decode(captured.out)
    assert not envelope["success"]
    assert envelope["error"]["details"] == "FINALIZER_PARTIAL"
    data = envelope["data"]["results"][0] if batch else envelope["data"]
    paths = [output / "one.txt", output / "two.txt"]
    assert data["output"] == str(paths[0])
    assert [item["path"] for item in data["artifacts"]] == [str(path) for path in paths]
    for path in paths:
        assert path.read_bytes() == b"new"
        assert str(path) in captured.err
    assert "existing.txt" not in captured.err and "missing.txt" not in captured.err


def test_unfinalized_file_is_not_a_delivery(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    staging = tmp_path / "private.txt"
    staging.write_bytes(b"private")
    artifact = ArtifactManifest("private", "primary", str(staging), staging.name)
    result = ConversionResult(task_id="private", success=False, artifacts=[artifact])
    JsonPresenter().present_single(result)
    JsonPresenter().present_batch([result], command="batch convert")
    TextPresenter().present_single(result)
    TextPresenter().present_batch([result])
    captured = capsys.readouterr()
    assert "private.txt" not in captured.out + captured.err


def test_interrupted_batch_distinguishes_unstarted_and_unconfirmed_work(capsys: pytest.CaptureFixture[str]) -> None:
    results = [
        stopped_result("running", reason="interrupted", unconfirmed=True),
        stopped_result("waiting", reason="interrupted"),
    ]
    JsonPresenter().present_batch(results, command="batch convert", interrupted=True)
    envelope = json.loads(capsys.readouterr().out)
    assert envelope["data"]["not_started"] == 1
    running, waiting = envelope["data"]["results"]
    assert running["details"] == {"execution_state": "cancellation_unconfirmed", "stop_reason": "interrupted"}
    assert waiting["details"] == {"execution_state": "not_started", "stop_reason": "interrupted"}
    assert running["error"]["details"] == "CLI_CANCELLATION_UNCONFIRMED"
    assert waiting["error"]["details"] == "CLI_NOT_STARTED"
    assert running["error"]["code"] == waiting["error"]["code"] == "operation_cancelled"
