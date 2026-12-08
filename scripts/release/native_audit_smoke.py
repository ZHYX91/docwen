"""Exercise native binaries without claiming an attested publication candidate."""

from __future__ import annotations

import argparse
import hashlib
import json
import marshal
import os
import platform
import re
import subprocess
import sys
import tomllib
from pathlib import Path
from types import CodeType
from typing import Any
from zipfile import ZipFile

if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts.release.smoke_isolation import isolated_environment, require
from tests.support.opc import create_office_package, vary_relationship_case, witness_png

REPO = Path(__file__).resolve().parents[2]
COMMON_MODULES = {
    "docwen_core.links._wiki": "packages/core/src/docwen_core/links/_wiki.py",
    "docwen_core.links._non_embed": "packages/core/src/docwen_core/links/_non_embed.py",
    "docwen_core.links._markdown_orchestrator": "packages/core/src/docwen_core/links/_markdown_orchestrator.py",
    "docwen_core.links._embed_dispatch": "packages/core/src/docwen_core/links/_embed_dispatch.py",
    "docwen_core.links.declared_resources": "packages/core/src/docwen_core/links/declared_resources.py",
    "docwen_core.opc_identity": "packages/core/src/docwen_core/opc_identity.py",
    "docwen_core.opc_reader": "packages/core/src/docwen_core/opc_reader.py",
    "docwen_core.docx_reader": "packages/core/src/docwen_core/docx_reader.py",
    "docwen_plugin_presentation.pptx_md.reader": (
        "packages/plugins/presentation/src/docwen_plugin_presentation/pptx_md/reader.py"
    ),
    "docwen_plugin_presentation.pptx_md.converter": (
        "packages/plugins/presentation/src/docwen_plugin_presentation/pptx_md/converter.py"
    ),
}
GUI_MODULES = {
    "docwen_gui.numbering_schemes": "packages/apps/gui/src/docwen_gui/numbering_schemes.py",
    "docwen_gui.view_models.action_area_vm": "packages/apps/gui/src/docwen_gui/view_models/action_area_vm.py",
    "docwen_gui.widgets.action_area": "packages/apps/gui/src/docwen_gui/widgets/action_area.py",
    "docwen_gui.widgets.settings.text_tab": "packages/apps/gui/src/docwen_gui/widgets/settings/text_tab.py",
    "docwen_gui.widgets.settings.document_tab": "packages/apps/gui/src/docwen_gui/widgets/settings/document_tab.py",
}


def identity(path: Path) -> dict[str, Any]:
    with path.open("rb") as stream:
        digest = hashlib.file_digest(stream, "sha256").hexdigest()
    return {"path": str(path), "bytes": path.stat().st_size, "sha256": digest}


def native_binary(directory: Path, name: str) -> Path:
    binary = directory.resolve(strict=True) / (name + (".exe" if os.name == "nt" else ""))
    with binary.open("rb") as stream:
        magic = stream.read(4)
    valid = (
        magic[:2] == b"MZ"
        if os.name == "nt"
        else magic in {b"\xcf\xfa\xed\xfe", b"\xfe\xed\xfa\xcf", b"\xca\xfe\xba\xbe"}
        if sys.platform == "darwin"
        else magic == b"\x7fELF"
    )
    require(valid, f"expected_native_binary:{binary}")
    return binary


def normalized_code(code: CodeType) -> CodeType:
    return code.replace(
        co_filename="<source-identity>",
        co_consts=tuple(normalized_code(item) if isinstance(item, CodeType) else item for item in code.co_consts),
    )


def inspect_modules(binary: Path, modules: dict[str, str]) -> dict[str, Any]:
    from PyInstaller.archive.readers import CArchiveReader

    archive = CArchiveReader(str(binary))
    names = [name for name in archive.toc if name.upper().endswith("PYZ.PYZ")]
    require(len(names) == 1, "expected_one_embedded_pyz")
    pyz = archive.open_embedded_archive(names[0])
    rows = {}
    for name, relative in modules.items():
        require(name in pyz.toc, f"frozen_module_missing:{name}")
        extracted = pyz.extract(name)
        if not isinstance(extracted, CodeType):
            raise TypeError(f"expected_frozen_code:{name}")
        actual = normalized_code(extracted)
        source = REPO / relative
        expected = normalized_code(compile(source.read_bytes(), str(source), "exec", dont_inherit=True, optimize=0))
        require(actual == expected, f"frozen_module_code_differs:{name}")
        rows[name] = {
            "source": identity(source),
            "frozenCodeSha256": hashlib.sha256(marshal.dumps(actual)).hexdigest(),
            "compiledSourceStructurallyEqual": True,
        }
    return rows


def inspect_locales(directory: Path) -> dict[str, Any]:
    rows = {}
    for source in sorted((REPO / "i18n/locales").glob("*.toml")):
        target = directory / "_internal/docwen/i18n/locales" / source.name
        require(target.read_bytes() == source.read_bytes(), f"packaged_locale_differs:{source.name}")
        values = tomllib.loads(target.read_text(encoding="utf-8"))
        require("numbering_scheme_unavailable" in values["action_area"], f"missing_numbering_message:{source.name}")
        rows[source.name] = identity(target)
    require(len(rows) == 12, "expected_twelve_packaged_locales")
    return rows


def run_process(
    binary: Path, arguments: list[str], work: Path, env: dict[str, str]
) -> subprocess.CompletedProcess[bytes]:
    try:
        result = subprocess.run([str(binary), *arguments], cwd=work, env=env, capture_output=True, timeout=150)
    except subprocess.TimeoutExpired as error:
        (work / "stdout.json").write_bytes(error.stdout or b"")
        (work / "stderr.log").write_bytes(error.stderr or b"")
        raise
    (work / "stdout.json").write_bytes(result.stdout)
    (work / "stderr.log").write_bytes(result.stderr)
    return result


def inspect_markdown(path: Path, kind: str, *, images: bool) -> None:
    text = path.read_text(encoding="utf-8")
    if kind == "docx":
        require("OPC TITLE WITNESS" in text and "OPC BODY WITNESS １" in text, "docx_text_lost")
    else:
        require(text.index("OPC SLIDE 1 WITNESS") < text.index("OPC SLIDE 2 WITNESS"), "slide_order_lost")
    if images:
        links = re.findall(r"!\[\[([^\]|]+)(?:\|[^\]]*)?\]\]", text)
        require(bool(links), "no_image_links")
        for link in links:
            image = (path.parent / link).resolve(strict=True)
            require(image.is_relative_to(path.parent.resolve()), "image_reference_escapes_result")
            require(image.read_bytes() == witness_png(), "image_bytes_changed")


def cli_case(binary: Path, fixture: Path, action: str, work: Path) -> dict[str, Any]:
    work.mkdir()
    env = isolated_environment(work)
    before = identity(fixture)
    output = work / "output"
    arguments = (
        [
            "convert",
            str(fixture),
            "--to",
            "md",
            "--extract-img",
            "--image-mode",
            "file",
            "--output-dir",
            str(output),
            "--json",
        ]
        if action == "convert"
        else ["validate", str(fixture), "--check", "symbol", "--report", str(work / "checked.docx"), "--json"]
    )
    process = run_process(binary, arguments, work, env)
    payload = json.loads(process.stdout.decode("utf-8"))
    require(identity(fixture) == before, "source_bytes_changed")
    expected = "duplicate" not in fixture.stem
    require(payload.get("success") is expected, f"unexpected_result:{fixture.name}:{payload}")
    require((process.returncode == 0) is expected, f"unexpected_exit:{fixture.name}:{process.returncode}")
    artifacts = [Path(item["path"]).resolve(strict=True) for item in payload.get("data", {}).get("artifacts", [])]
    require(all(path.is_relative_to(work.resolve()) for path in artifacts), "artifact_outside_owned_work")
    if not expected:
        error = payload.get("error", {})
        admission = error.get("details", {}).get("admission", {})
        require(error.get("code") == "file_container_invalid", "wrong_rejection_category")
        require(admission.get("reason_code") == "FILE_CONTAINER_INVALID", "wrong_admission_rejection")
        require("duplicate OPC part:" in admission.get("reason_message", ""), "duplicate_part_not_diagnosed")
        require(
            not artifacts and not any(path.is_file() for path in output.rglob("*")),
            "rejection_published_partial_output",
        )
        require(not (work / "checked.docx").exists(), "rejection_published_report")
    elif action == "convert":
        markdown = [path for path in artifacts if path.suffix == ".md"]
        require(len(markdown) == 1, "expected_one_markdown")
        inspect_markdown(markdown[0], fixture.suffix[1:], images=True)
        images = [path for path in artifacts if path.suffix == ".png"]
        require(len(images) == (1 if fixture.suffix == ".docx" else 2), "image_count_changed")
        require(all(path.read_bytes() == witness_png() for path in images), "image_bytes_changed")
    else:
        from docx import Document

        report = work / "checked.docx"
        document = Document(str(report))
        comments = [comment.text for comment in document.comments]
        require(len(comments) == 2 and "EXISTING COMMENT WITNESS" in comments, "existing_comment_lost")
        require(document.paragraphs[1].text == "OPC BODY WITNESS １", "proofread_source_text_changed")
        require(document.sections[0].header.paragraphs[0].text == "HEADER WITNESS", "header_lost")
        require(document.sections[0].footer.paragraphs[0].text == "FOOTER WITNESS", "footer_lost")
    return {
        "command": [str(binary), *arguments],
        "exitCode": process.returncode,
        "input": before,
        "inputUnchanged": True,
        "response": payload,
        "artifacts": [identity(path) for path in artifacts],
    }


def gui_case(binary: Path, fixture: Path, work: Path) -> dict[str, Any]:
    work.mkdir()
    env = isolated_environment(work)
    before = identity(fixture)
    output = work / "output"
    output.mkdir()
    report = work / "gui-report.json"
    env.update(
        {
            "DOCWEN_GUI_TEST_AUTOCLOSE_MS": "120000",
            "DOCWEN_GUI_TEST_CONVERSION_REPORT": str(report),
            "DOCWEN_GUI_TEST_CONVERSION_INPUT": str(fixture),
            "DOCWEN_GUI_TEST_CONVERSION_OUTPUT_DIR": str(output),
            "DOCWEN_GUI_TEST_CONVERSION_TARGET": "md",
            "DOCWEN_GUI_TEST_CONVERSION_SURFACE": "action",
            "DOCWEN_GUI_TEST_CONVERSION_TIMEOUT_MS": "90000",
            "DOCWEN_GUI_DISABLE_STATE_SAVE": "1",
        }
    )
    process = run_process(binary, [], work, env)
    require(process.returncode == 0, f"native_gui_failed:{process.returncode}")
    payload = json.loads(report.read_text(encoding="utf-8"))
    require(payload.get("success") is True and payload.get("status") == "completed", f"gui_failed:{payload}")
    result = Path(payload["outputPath"]).resolve(strict=True)
    require(result.is_relative_to(output.resolve()), "gui_output_outside_destination")
    inspect_markdown(result, fixture.suffix[1:], images=False)
    require(identity(fixture) == before, "gui_source_changed")
    return {
        "binary": identity(binary),
        "input": before,
        "inputUnchanged": True,
        "response": payload,
        "output": identity(result),
    }


def cli_wiki_case(binary: Path, work: Path) -> dict[str, Any]:
    """Read a real native CLI export independently through python-docx."""
    from docx import Document
    from docx.oxml.ns import qn

    work.mkdir()
    source, target, output = (work / name for name in ("source.md", "Note.md", "result.docx"))
    source.write_text(
        "\n\n".join(
            [
                "Plain: [[Note]]",
                r"Escaped one: \![[Note]]",
                r"Escaped three: \\\![[Note]]",
                r"Even two embed: \\![[Note]]",
                "Real embed: ![[Note]]",
                r"Escaped bracket: \[[Note]]",
            ]
        ),
        encoding="utf-8",
    )
    target.write_text("EMBEDDED SENTINEL\n", encoding="utf-8")
    before = [identity(path) for path in (source, target)]
    arguments = ["convert", str(source), "--to", "docx", "--output", str(output), "--json"]
    process = run_process(binary, arguments, work, isolated_environment(work))
    payload = json.loads(process.stdout.decode("utf-8"))
    require(process.returncode == 0 and payload.get("success") is True, f"native_wiki_export_failed:{payload}")
    document = Document(output)
    paragraphs = [paragraph.text for paragraph in document.paragraphs]
    require(
        paragraphs
        == [
            "Plain: Note",
            "Escaped one: !Note",
            r"Escaped three: \!Note",
            r"Even two embed: \EMBEDDED SENTINEL",
            "Real embed: EMBEDDED SENTINEL",
            "Escaped bracket: [[Note]]",
        ],
        f"native_wiki_escape_semantics_changed:{paragraphs}",
    )
    links = list(document.element.body.iter(qn("w:hyperlink")))
    require(len(links) == 3, "native_wiki_navigation_link_count_changed")
    targets = [document.part.rels[link.get(qn("r:id"))].target_ref for link in links]
    require(targets == [target.resolve().as_uri()] * 3, "native_wiki_navigation_target_changed")
    require(before == [identity(path) for path in (source, target)], "native_wiki_source_changed")
    return {
        "command": [str(binary), *arguments],
        "exitCode": process.returncode,
        "inputs": before,
        "inputsUnchanged": True,
        "response": payload,
        "output": identity(output),
        "paragraphs": paragraphs,
        "hyperlinkTargets": targets,
    }


def extract_windows(builder: Path, destination: Path, evidence: Path) -> None:
    """Read the actual ZIP back and match every extracted byte to its build manifest."""
    from scripts.release.build_production_candidate import capture_payload

    archive_path = builder / "DocWen-windows-x64.zip"
    expected = json.loads((builder / "evidence/payload-manifest.json").read_text(encoding="utf-8"))["files"]
    destination.mkdir(parents=True, exist_ok=False)
    evidence.mkdir(parents=True, exist_ok=False)
    record: dict[str, Any] = {
        "classification": "UNATTESTED_NATIVE_SMOKE",
        "success": False,
        "archive": identity(archive_path),
        "destination": str(destination),
    }
    try:
        with ZipFile(archive_path) as archive:
            entries = archive.infolist()
            require([entry.filename for entry in entries] == [row["path"] for row in expected], "zip_inventory_changed")
            for entry, row in zip(entries, expected, strict=True):
                target = (destination / entry.filename).resolve()
                require(target.is_relative_to(destination.resolve()), "zip_member_escapes_destination")
                require(entry.file_size == row["bytes"], "zip_member_size_changed")
            archive.extractall(destination)
        require(capture_payload(destination) == expected, "extracted_windows_payload_differs")
        record.update(
            success=True, verifiedFiles=len(expected), manifest=identity(builder / "evidence/payload-manifest.json")
        )
    except BaseException as error:
        record["error"] = f"{type(error).__name__}: {error}"
        raise
    finally:
        (evidence / "archive-roundtrip.json").write_text(json.dumps(record, indent=2), encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--binary-dir", type=Path)
    mode.add_argument("--windows-builder-output", type=Path)
    parser.add_argument("--extract-dir", type=Path)
    parser.add_argument("--evidence-dir", type=Path, required=True)
    parser.add_argument("--gui", action="store_true")
    args = parser.parse_args()
    if args.windows_builder_output is not None:
        if args.extract_dir is None:
            parser.error("--windows-builder-output requires --extract-dir")
        extract_windows(
            args.windows_builder_output.resolve(strict=True), args.extract_dir.resolve(), args.evidence_dir.resolve()
        )
        return
    directory = args.binary_dir.resolve(strict=True)
    work = args.evidence_dir.resolve()
    work.mkdir(parents=True, exist_ok=False)
    record: dict[str, Any] = {
        "classification": "UNATTESTED_NATIVE_SMOKE",
        "success": False,
        "sourceCommit": subprocess.check_output(
            ["git", "-c", f"safe.directory={REPO}", "rev-parse", "HEAD"], cwd=REPO, text=True
        ).strip(),
        "sourceTree": subprocess.check_output(
            ["git", "-c", f"safe.directory={REPO}", "rev-parse", "HEAD^{tree}"], cwd=REPO, text=True
        ).strip(),
        "host": {"platform": platform.platform(), "machine": platform.machine(), "python": platform.python_version()},
        "lock": identity(REPO / "uv.lock"),
        "cliCases": [],
        "guiCases": [],
        "limitations": [
            "No official candidate attestation, publication, Store installation, Developer ID or notarization.",
            "Cancellation-at-parse/staged-image is source-runtime evidence; this probe binds identical compiled code, not those native timing cases.",
            "All twelve locale resources are byte-verified; GUI execution is the actual configured default locale, not twelve complete language flows.",
            "Missing-numbering selection deletion/recovery remains source Qt evidence; this native gate binds its compiled code/resources and runs normal GUI conversions.",
        ],
    }
    try:
        binary = native_binary(directory, "DocWenCLI")
        record["cliBinary"] = identity(binary)
        record["locales"] = inspect_locales(directory)
        record["cliModules"] = inspect_modules(binary, COMMON_MODULES)
        record["wikiCase"] = cli_wiki_case(binary, work / "wiki-escape")
        fixtures = work / "fixtures"
        fixtures.mkdir()
        for kind in ("docx", "pptx"):
            control = fixtures / f"control.{kind}"
            create_office_package(control, kind)
            varied = fixtures / f"case.{kind}"
            varied.write_bytes(control.read_bytes())
            vary_relationship_case(varied, graph_witnesses=True)
            duplicate = fixtures / f"duplicate.{kind}"
            duplicate.write_bytes(control.read_bytes())
            with ZipFile(duplicate, "a") as archive:
                member = next(name for name in archive.namelist() if name.endswith(".png"))
                archive.writestr(member.swapcase(), archive.read(member))
            for fixture in (control, varied, duplicate):
                record["cliCases"].append(cli_case(binary, fixture, "convert", work / f"{fixture.name}-convert"))
            if kind == "docx":
                for fixture in (control, varied):
                    record["cliCases"].append(cli_case(binary, fixture, "validate", work / f"{fixture.name}-validate"))
        if args.gui:
            gui = native_binary(directory, "DocWen")
            record["guiBinary"] = identity(gui)
            record["guiModules"] = inspect_modules(gui, COMMON_MODULES | GUI_MODULES)
            for kind in ("docx", "pptx"):
                record["guiCases"].append(gui_case(gui, fixtures / f"case.{kind}", work / f"{kind}-gui"))
        record["success"] = True
    except BaseException as error:
        record["error"] = f"{type(error).__name__}: {error}"
        raise
    finally:
        (work / "acceptance.json").write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
