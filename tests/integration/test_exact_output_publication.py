"""An exact output path grants no permission to publish sibling files."""

import csv
import json
from pathlib import Path

import pytest
from openpyxl import Workbook
from PIL import Image

from docwen_application.controller import ApplicationController
from docwen_bundle.runtime_factory import create_runtime_port
from docwen_cli.main import main
from docwen_core.models import ArtifactManifest, ConversionRequest, FileRef, OutputPolicy
from docwen_runtime.output.finalizer import OutputFinalizer

pytestmark = pytest.mark.integration


def _source(tmp_path: Path, target: str, count: int) -> Path:
    if target in {"png", "tif"}:
        import pymupdf

        path = tmp_path / "s.pdf"
        with pymupdf.open() as doc:
            for _ in range(count):
                doc.new_page(width=36, height=36)
            doc.save(str(path))
        return path

    path = tmp_path / "s.xlsx"
    book = Workbook()
    for index in range(count):
        sheet = book.active if index == 0 else book.create_sheet()
        assert sheet is not None
        sheet.title = str(index)
        sheet.append(["value", index])
    book.save(path)
    return path


@pytest.mark.parametrize("target", ["csv", "tsv", "png", "tif"])
@pytest.mark.parametrize("count", [1, 2])
def test_exact_overwrite_authorizes_one_actual_file(tmp_path, capsys, target, count):
    source = _source(tmp_path, target, count)
    original = source.read_bytes()
    parent = tmp_path / "published"
    parent.mkdir()
    chosen = parent / f"exact.{target}"
    sibling = parent / ("s_page_02.png" if target == "png" else f"s_1.{target}")
    chosen.write_bytes(b"previous result")
    sibling.write_bytes(b"unrelated sibling")
    controller = ApplicationController(runtime_port=create_runtime_port())
    controller.start()
    try:
        code = main(
            ["convert", str(source), "--to", target, "--output", str(chosen), "--overwrite", "--json"],
            controller=controller,
        )
        envelope = json.loads(capsys.readouterr().out)
        assert source.read_bytes() == original
        assert sibling.read_bytes() == b"unrelated sibling"
        assert set(parent.iterdir()) == {chosen, sibling}
        if count == 2 and target != "tif":
            assert chosen.read_bytes() == b"previous result"
            assert code == 2 and envelope["error"]["code"] == "invalid_input", envelope
            assert "--output-dir" in envelope["error"]["message"]
            directory = tmp_path / "all"
            assert (
                main(
                    ["convert", str(source), "--to", target, "--output-dir", str(directory), "--json"],
                    controller=controller,
                )
                == 0
            )
            assert len(list(directory.glob(f"*.{target}"))) == 2
            return
        assert code == 0 and Path(envelope["data"]["output"]) == chosen, envelope
        if target in {"png", "tif"}:
            with Image.open(chosen) as image:
                assert image.format == ("PNG" if target == "png" else "TIFF")
                assert getattr(image, "n_frames", 1) == count
                image.verify()
        else:
            with chosen.open(encoding="utf-8-sig", newline="") as handle:
                assert list(csv.reader(handle, delimiter="\t" if target == "tsv" else ",")) == [["value", "0"]]
    finally:
        controller.stop()


@pytest.mark.parametrize("kind", ["auxiliary", "log", "manifest", "preconversion"])
@pytest.mark.parametrize("mode", ["overwrite", "error"])
def test_exact_output_rejects_supplementary_files_before_creating_parent(tmp_path, kind, mode):
    primary = tmp_path / "staged.docx"
    primary.write_bytes(b"main")
    extra = tmp_path / "supplement.bin"
    extra.write_bytes(b"extra")
    artifacts = [
        ArtifactManifest("primary", "primary", str(primary), primary.name, is_primary=True),
        ArtifactManifest(
            "extra",
            "auxiliary" if kind == "preconversion" else kind,
            str(extra),
            extra.name,
            metadata={"source": "preconversion"} if kind == "preconversion" else {},
        ),
    ]
    destination = tmp_path / "published" / "chosen.docx"
    with pytest.raises(ValueError, match="--output-dir"):
        OutputFinalizer().finalize(
            "exact", artifacts, OutputPolicy(output_path=str(destination), overwrite_mode=mode), input_path="s.pdf"
        )
    assert not destination.parent.exists()


def test_exact_output_with_audit_rejects_before_conversion_and_never_writes_failure_manifest(
    tmp_path, round_trip_runtime, monkeypatch
):
    source = _source(tmp_path, "csv", 1)
    chosen = tmp_path / "exact.csv"
    chosen.write_bytes(b"previous result")

    def unexpected(*_args, **_kwargs):
        pytest.fail("exact plus audit must fail before workspace creation")

    monkeypatch.setattr("docwen_runtime.workspace.manager.WorkspaceManager.create", unexpected)
    result = round_trip_runtime.execute(
        ConversionRequest(
            request_id="audit-exact",
            input_refs=[FileRef(str(source), "xlsx", "spreadsheet")],
            target_format="csv",
            config_snapshot={"output": {"manifest": {"save_to_output": True}}},
            output_policy=OutputPolicy(output_path=str(chosen), overwrite_mode="overwrite"),
        )
    )
    assert not result.success and not result.artifacts
    assert result.error.diagnostic_code == "OUTPUT_DIRECTORY_REQUIRED"
    assert any(d.code == "OUTPUT_MANIFEST_WRITE_FAILED" for d in result.diagnostics)
    assert chosen.read_bytes() == b"previous result"
    assert not list(tmp_path.glob("manifest*.json"))
