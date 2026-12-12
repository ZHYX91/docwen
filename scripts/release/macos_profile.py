"""Upgrade synthetic released preferences using only the extracted macOS CLI."""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import tomllib
from pathlib import Path
from typing import Any

from docx import Document
from scripts.release.macos_functional_cases import identity, input_fingerprint, require

# Sparse overrides using public keys from the last release and the first
# generation that separated user settings from application defaults.
_PROFILES = {
    "0.24.2": {
        "ocr.toml": b'language = "japanese"\n',
        "template_fill.toml": b'list_separator = " / "\n',
        "image.toml": b'to_md_optimization = "invoice_cn"\n',
    },
    "0.9.0": {
        "conversion.toml": b'[md_to_docx]\nlist_separator = " / "\n',
        "image.toml": b'ocr_language = "japanese"\nto_md_enable_optimization = true\n',
    },
}
_SAMPLE = """# 项目验收记录

保留原件与附件。Review DW-7309.

| 事项 | 数量 |
| --- | --- |
| 样本文档 | 37 |
| 校对记录 | 19 |
"""


def _snapshot(directory: Path) -> dict[str, bytes]:
    return {path.name: path.read_bytes() for path in directory.glob("*.toml")}


def _run(binary: Path, root: Path, source: Path, target: str, name: str, *, reject: bool = False) -> Path:
    output = root / name
    env = {k: v for k, v in os.environ.items() if not k.startswith(("DOCWEN_", "PYTHON", "XDG_"))}
    env.update(HOME=str(root / "home"), DOCWEN_DATA_DIR=str(root / "trial"), DOCWEN_RUNTIME_ROOT=str(root / "runtime"))
    before = input_fingerprint(source)
    result = subprocess.run(
        [str(binary), "convert", str(source), "--to", target, "--output-dir", str(output), "--json"],
        cwd=root,
        env=env,
        capture_output=True,
        encoding="utf-8",
        timeout=180,
    )
    require(input_fingerprint(source) == before, f"{name}: conversion changed its input")
    payload = json.loads(result.stdout)
    if reject:
        require(
            result.returncode == 4
            and payload["success"] is False
            and "Newer text.toml preferences" in payload["error"]["message"]
            and not output.exists(),
            "future profile did not fail closed",
        )
        return output
    require(result.returncode == 0 and payload["success"] is True, f"{name}: conversion failed")
    [document] = output.rglob(f"*.{target}")
    require(document.resolve(strict=True).is_relative_to(output), f"{name}: nonlocal output")
    reported = Path(payload["data"]["output"]).resolve(strict=True)
    require(reported == document.resolve(strict=True), f"{name}: CLI did not report the verified document")
    return document


def _verify_upgrade(configs: Path, originals: dict[str, bytes]) -> Path:
    migrated = _snapshot(configs)
    parsed = {name: tomllib.loads(data.decode()) for name, data in migrated.items()}
    require(parsed["conversion.toml"]["output_locale"] == "en_US", "lost locale")
    require(parsed["template_fill.toml"]["list_separator"] == " / ", "lost list separator")
    require(parsed["ocr.toml"]["language"] == "japanese", "lost OCR language")
    require(parsed["image.toml"]["to_md_optimization"] == "invoice_cn", "lost image preference")
    require(
        "ocr_language" not in parsed["image.toml"] and "to_md_enable_optimization" not in parsed["image.toml"],
        "legacy image keys retained",
    )
    require("list_separator" not in parsed["conversion.toml"].get("md_to_docx", {}), "legacy separator retained")
    require(parsed["text.toml"]["heading_numbering_migration_version"] == 1, "missing heading migration")
    require(parsed["text.toml"]["heading_numbering_render_mode"] == "text", "unexpected rendering mode")
    require(migrated["gui.toml"] == originals["gui.toml"], "unrelated preferences changed")
    [backup] = configs.glob("before-preferences-v1-*")
    expected = {"complete": b"1\n"}
    for name in migrated.keys() | originals.keys():
        if migrated.get(name) != originals.get(name):
            if name in originals:
                expected[name] = originals[name]
            else:
                expected[name + ".absent"] = b""
    require({p.name: p.read_bytes() for p in backup.iterdir()} == expected, "invalid preference recovery set")
    return backup


def _check_docx(path: Path) -> None:
    document = Document(path)
    paragraphs = "\n".join(p.text for p in document.paragraphs)
    require("项目验收记录" in paragraphs and "保留原件与附件。Review DW-7309." in paragraphs, "missing document text")
    rows = [[c.text.strip() for c in r.cells] for table in document.tables for r in table.rows]
    require(["样本文档", "37"] in rows and ["校对记录", "19"] in rows, "missing document table")


def _exercise(binary: Path, root: Path, preferences: dict[str, bytes]) -> dict[str, Any]:
    root.mkdir()
    (root / "home").mkdir()
    source = root / "验收样例 DW-7309.md"
    source.write_bytes(_SAMPLE.encode())
    original_input = input_fingerprint(source)
    original = root / "prior" / "configs"
    original.mkdir(parents=True)
    originals = {
        **preferences,
        "gui.toml": b'# retained\n[language]\nlocale = "en_US"\n',
        "text.toml": b'heading_numbering_render_mode = "text"\n',
    }
    for name, data in originals.items():
        (original / name).write_bytes(data)
    baseline = {name: input_fingerprint(original / name) for name in originals}
    configs = shutil.copytree(original, root / "trial" / "configs")
    # Only the trial copy sees an unsupported future version. Preserve the
    # refused generation, restore the known input, then retry in a new process.
    text = configs / "text.toml"
    text.write_bytes(originals[text.name] + b"heading_numbering_migration_version = 2\n")
    invalid = _snapshot(configs)
    _run(binary, root, source, "docx", "refused", reject=True)
    require(
        _snapshot(configs) == invalid and not list(configs.glob("before-preferences-*")), "rejected profile changed"
    )
    text.rename(root / "rejected.toml")
    shutil.copyfile(original / text.name, text)

    document = _run(binary, root, source, "docx", "upgraded")
    _check_docx(document)
    backup = _verify_upgrade(configs, originals)
    upgraded = _snapshot(configs)
    markdown = _run(binary, root, document, "md", "roundtrip")
    content = markdown.read_text(encoding="utf-8-sig")
    for token in ("项目验收记录", "保留原件与附件", "DW-7309", "样本文档", "37", "校对记录", "19"):
        require(token in content, f"round trip lost {token}")
    require(
        _snapshot(configs) == upgraded and _verify_upgrade(configs, originals) == backup, "non-idempotent migration"
    )

    # Follow the public manual recovery procedure on the synthetic trial only.
    saved = shutil.copytree(root / "trial", root / "saved-upgrade")
    moved = root / "moved-aside"
    moved.mkdir()
    for marker in backup.glob("*.toml.absent"):
        (configs / marker.stem).rename(moved / marker.stem)
    for prior in backup.glob("*.toml"):
        shutil.copyfile(prior, configs / prior.name)
    require(_snapshot(configs) == originals, "manual rollback mismatch")
    require(_snapshot(saved / "configs") == upgraded, "upgraded preferences not preserved")
    require(_snapshot(original) == originals and input_fingerprint(source) == original_input, "original changed")
    require(
        all(input_fingerprint(original / name) == baseline[name] for name in originals), "original profile replaced"
    )
    return {
        "source": identity(source),
        "docx": identity(document),
        "markdown": identity(markdown),
        "originalConfig": {name: identity(original / name) for name in sorted(originals)},
        "futureVersionRejected": True,
        "repeatLaunchStable": True,
        "manualRollback": "restored-original-bytes",
    }


def run_profile_upgrade(binary: Path, root: Path) -> dict[str, Any]:
    root.mkdir()
    root = root.resolve(strict=True)
    profiles = {tag: _exercise(binary, root / tag, prefs) for tag, prefs in _PROFILES.items()}
    return {"status": "passed", "profiles": profiles}


def profile_checks_passed(result: dict[str, Any]) -> bool:
    profiles = result.get("profiles", {})
    return (
        result.get("status") == "passed"
        and set(profiles) == set(_PROFILES)
        and all(
            record.get("manualRollback") == "restored-original-bytes"
            and record.get("futureVersionRejected") is True
            and record.get("repeatLaunchStable") is True
            and all(record.get(key) for key in ("originalConfig", "source", "docx", "markdown"))
            for record in profiles.values()
        )
    )
