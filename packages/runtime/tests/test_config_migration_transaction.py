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


def test_sparse_profile_direct_upgrade_and_manual_rollback(tmp_path):
    import shutil

    user = tmp_path / "user"
    user.mkdir()
    old = {
        "image.toml": b'# retain\nocr_language = "japanese"\nsize_limit = 128\nto_md_enable_optimization = true\n',
        "conversion.toml": b'[md_to_docx]\nlist_separator = ""\neach_line_paragraph = true\n',
        "document.toml": b'to_md_enable_optimization = false\nto_md_optimization_type = "gongwen"\n',
        "layout.toml": b'to_md_enable_optimization = true\nto_md_optimization_type = "custom"\n',
        "output.toml": b'[directory]\nmode = "source"\n',
    }
    for name, data in old.items():
        (user / name).write_bytes(data)
    loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=user)
    for _ in range(2):
        assert loader.config.ocr.language == "japanese"
        assert loader.config.image.to_md_optimization == "invoice_cn"
        assert loader.config.layout.to_md_optimization == "custom"
        assert loader.config.document.to_md_optimization == "none"
        assert loader.config.template_fill.list_separator == ""
        assert loader.config.image.size_limit == 128
        assert "# retain" in (user / "image.toml").read_text()
        loader.reload()
    assert loader.set_value("ocr.language", "latin")
    newer = shutil.copytree(user, tmp_path / "newer")
    (backup,) = user.glob("before-preferences-v1-*")
    assert (backup / "complete").read_bytes() == b"1\n"
    for file in backup.glob("*.toml"):
        shutil.copyfile(file, user / file.name)
    for marker in backup.glob("*.toml.absent"):
        (user / marker.stem).unlink()
    assert {p.name: p.read_bytes() for p in user.glob("*.toml")} == old
    assert tomllib.loads((newer / "ocr.toml").read_text())["language"] == "latin"


def test_current_explicit_overrides_win_over_old_names(tmp_path):
    (tmp_path / "image.toml").write_text('ocr_language = "japanese"\n')
    (tmp_path / "ocr.toml").write_text('language = "english"\n')
    (tmp_path / "conversion.toml").write_text('[md_to_docx]\nlist_separator = "|"\n')
    (tmp_path / "template_fill.toml").write_text('list_separator = ""\n')
    loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert loader.config.ocr.language == "english"
    assert loader.config.template_fill.list_separator == ""


@pytest.mark.parametrize(
    ("name", "content"),
    [
        ("text.toml", "heading_numbering_migration_version = 2"),
        ("gui_config.toml", "[window]"),
        ("ocr.toml", "[broken"),
        ("logger.toml", "console_colorize = 123"),
    ],
)
def test_unsafe_generation_is_left_in_place(tmp_path, name, content):
    (tmp_path / "image.toml").write_text('ocr_language = "japanese"\n')
    (tmp_path / name).write_text(content)
    original = {p: p.read_bytes() for p in tmp_path.iterdir()}
    with pytest.raises((ConfigSemanticError, tomllib.TOMLDecodeError)):
        ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert {p: p.read_bytes() for p in tmp_path.iterdir()} == original


def test_concurrent_edit_of_destination_aborts_migration(tmp_path, monkeypatch):
    from docwen_runtime.config import loader

    source = tmp_path / "image.toml"
    source.write_text('ocr_language = "japanese"\n')
    destination = tmp_path / "ocr.toml"
    plan = loader.migrate_preferences

    def edit_after_plan(files):
        result = plan(files)
        destination.write_text('language = "english"\n')
        return result

    monkeypatch.setattr(loader, "migrate_preferences", edit_after_plan)
    with pytest.raises(OSError, match="changed"):
        ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert source.read_text() == 'ocr_language = "japanese"\n'
    assert destination.read_text() == 'language = "english"\n'
    assert not list(tmp_path.glob("before-preferences-v1-*"))


def test_readonly_original_is_not_replaced(tmp_path):
    source = tmp_path / "image.toml"
    source.write_text('ocr_language = "japanese"\n')
    mode = source.stat().st_mode
    source.chmod(0o400)
    try:
        with pytest.raises(OSError, match="migration"):
            ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
        assert source.read_text() == 'ocr_language = "japanese"\n'
        assert not (tmp_path / "ocr.toml").exists()
    finally:
        source.chmod(mode)


@pytest.mark.parametrize("name", ["gui.toml", "conversion.toml"])
@pytest.mark.parametrize("phase", ["before", "after", "restart"])
def test_migration_preserves_external_edits(tmp_path, legacy, monkeypatch, name, phase):
    from docwen_runtime import file_transactions as tx

    target = tmp_path / name
    external = b"# edited elsewhere" + b"\n"
    journal = tmp_path / tx.CONFIG_JOURNAL_NAME
    save = toml_io.save_toml_document

    def edit(path, doc):
        if path == target and phase == "before":
            target.write_bytes(external)
        save(path, doc)
        if path == target:
            if phase == "restart":
                raise KeyboardInterrupt
            if phase == "after":
                target.write_bytes(external)
                raise OSError("interruption")

    with monkeypatch.context() as patch:
        patch.setattr(toml_io, "save_toml_document", edit)
        with pytest.raises(KeyboardInterrupt if phase == "restart" else OSError):
            ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    if phase == "restart":
        target.write_bytes(external)
    assert target.read_bytes() == external
    with pytest.raises(tx.ConfigJournalError, match="External preference edit"):
        ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert journal.is_file()
    assert target.read_bytes() == external
    if target in legacy:
        target.write_bytes(legacy[target])
    else:
        target.unlink()
    ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert not journal.exists()
    assert tomllib.loads((tmp_path / "conversion.toml").read_text()) == {"output_locale": "zh_CN"}


def test_interrupted_migration_restores_only_confirmed_writes(tmp_path, legacy, monkeypatch):
    from docwen_runtime import file_transactions as tx

    def interrupt(*args, **kwargs):
        raise KeyboardInterrupt

    with monkeypatch.context() as patch:
        patch.setattr(tx, "mark_transaction_committed", interrupt)
        with pytest.raises(KeyboardInterrupt):
            ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert (tmp_path / "conversion.toml").exists()
    with pytest.raises(ConfigSemanticError):
        ConfigLoader(
            base_dir=PROJECT_CONFIGS,
            user_dir=tmp_path,
            runtime_overrides={"output": {"directory": {"mode": "not-a-mode"}}},
        )
    assert {p: p.read_bytes() for p in tmp_path.glob("*.toml")} == legacy
    assert not (tmp_path / tx.CONFIG_JOURNAL_NAME).exists()


def test_edit_while_staging_rollback_is_preserved(tmp_path, legacy, monkeypatch):
    from docwen_runtime import file_transactions as tx
    from docwen_runtime.config import loader

    target = tmp_path / "gui.toml"
    external = b"# outside edit while staging rollback"

    def fail_commit(*args, **kwargs):
        raise OSError("commit failed")

    def change_during_restore(path, content):
        if path == target:
            path.write_bytes(external)
        toml_io.atomic_write_bytes(path, content)

    monkeypatch.setattr(tx, "mark_transaction_committed", fail_commit)
    monkeypatch.setattr(loader, "atomic_write_bytes", change_during_restore)
    with pytest.raises(OSError, match="migration"):
        ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert target.read_bytes() == external
    assert (tmp_path / tx.CONFIG_JOURNAL_NAME).is_file()


def test_migration_rechecks_read_only_inputs_after_writes(tmp_path, monkeypatch):
    source = tmp_path / "template_fill.toml"
    source.write_bytes(b"gongwen_numbering_text = true\n")
    target = tmp_path / "text.toml"
    original = b'heading_numbering_render_mode = "word_native"\n'
    target.write_bytes(original)
    external = b"gongwen_numbering_text = false\n"
    save = toml_io.save_toml_document

    def edit(path, doc):
        if path == target:
            source.write_bytes(external)
        save(path, doc)

    with monkeypatch.context() as patch:
        patch.setattr(toml_io, "save_toml_document", edit)
        with pytest.raises(OSError, match="migration"):
            ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert source.read_bytes() == external
    assert target.read_bytes() == original
    ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
    assert tomllib.loads(target.read_text())["heading_numbering_render_mode"] == "word_native"
