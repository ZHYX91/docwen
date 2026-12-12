"""Reload migrates one validated generation or restores every original."""

from __future__ import annotations

import tomllib
from pathlib import Path

import pytest

from docwen_runtime import toml_io
from docwen_runtime.config.loader import ConfigLoader
from docwen_runtime.config.validation import ConfigSemanticError

from ._config_loader_support import PROJECT_CONFIGS

pytestmark = pytest.mark.unit


@pytest.fixture
def legacy(tmp_path: Path) -> dict[Path, bytes]:
    files = {
        tmp_path / "gui.toml": b'[font]\nsize_preset = "xlarge"\n[language]\nlocale = "zh_CN" # retain\n',
        tmp_path / "text.toml": b'heading_numbering_render_mode = "word_native"\n',
    }
    for path, data in files.items():
        path.write_bytes(data)
    return files


def test_runtime_error_cannot_partially_migrate(tmp_path, legacy):
    with pytest.raises(ConfigSemanticError, match=r"output\.directory\.mode"):
        ConfigLoader(
            base_dir=PROJECT_CONFIGS,
            user_dir=tmp_path,
            runtime_overrides={"output": {"directory": {"mode": "not-a-mode"}}},
        )
    assert {p: p.read_bytes() for p in tmp_path.glob("*.toml")} == legacy


def test_second_failure_restores_generation_then_retry_is_idempotent(tmp_path, legacy, monkeypatch):
    save = toml_io.save_toml_document
    writes = []

    def fail_second(path, doc):
        writes.append(path)
        if len(writes) == 2:
            raise OSError("simulated write failure")
        save(path, doc)

    monkeypatch.setattr(toml_io, "save_toml_document", fail_second)
    with pytest.raises(OSError, match="migration"):
        ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert len(writes) == 2
    assert {p: p.read_bytes() for p in tmp_path.glob("*.toml")} == legacy
    loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert len(writes) == 5
    assert "# retain" in (tmp_path / "gui.toml").read_text()
    assert tomllib.loads((tmp_path / "conversion.toml").read_text()) == {"output_locale": "zh_CN"}
    loader.reload()
    assert len(writes) == 5

    copies = list(tmp_path.glob("before-preferences-v1-*"))
    assert len(copies) == 2
    for copy in copies:
        assert (copy / "complete").read_bytes() == b"1\n"
        assert (copy / "conversion.toml.absent").is_file()
        assert {p: (copy / p.name).read_bytes() for p in legacy} == legacy


def test_recovery_copy_failure_leaves_preferences_untouched(tmp_path, legacy, monkeypatch):
    from docwen_runtime.config import loader

    def fail_backup(path, data):
        raise OSError("unavailable recovery storage")

    monkeypatch.setattr(loader, "atomic_write_bytes", fail_backup)
    with pytest.raises(OSError, match="migration"):
        ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert {p: p.read_bytes() for p in tmp_path.glob("*.toml")} == legacy
    assert not list(tmp_path.glob("before-preferences-v1-*/complete"))
