"""Focused tests split from test_config_loader.py."""

from __future__ import annotations

from ._config_loader_support import (
    PROJECT_CONFIGS,
    Path,
    pytest,
    write_minimal_base_config_tree,
)

pytestmark = pytest.mark.unit


def test_default_user_config_dir_honors_internal_isolation_override(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    from docwen_runtime.config.loader import _default_user_config_dir

    isolated = tmp_path / "isolated-config"
    monkeypatch.setenv("DOCWEN_CONFIG_DIR", str(isolated))

    assert _default_user_config_dir() == isolated


class TestConfigLoadFromRealDirectory:
    """Verify the config system loads from the project configs/ dir."""

    def test_loads_real_config_with_expected_sections(self) -> None:
        from docwen_runtime.config.loader import ConfigLoader

        loader = ConfigLoader(base_dir=PROJECT_CONFIGS)
        config = loader.config

        # Core sections from the new layout
        assert config.gui.window.default_mode in {"single", "batch"}
        assert config.output.directory.mode in {"source", "custom"}
        assert config.logger.enable in {True, False}

        # Domain-root sections
        assert isinstance(config.document.as_dict(), dict)
        assert isinstance(config.numbering.as_dict(), dict)
        assert isinstance(config.link.as_dict(), dict)
        assert isinstance(config.text.as_dict(), dict)
        assert isinstance(config.proofread.as_dict(), dict)

    def test_markdown_defaults_do_not_embed_cleanup(self) -> None:
        # The registry model puts clean rules in numbering/cleanup.toml
        # and add schemes in numbering/add.toml — two separate files.
        import tomllib

        add_content = tomllib.loads((PROJECT_CONFIGS / "numbering" / "add.toml").read_text(encoding="utf-8"))
        assert "cleanup" not in add_content

    def test_cleanup_rules_are_built_from_snapshot_without_core_mutation(self) -> None:
        from docwen_core.text import heading_numbering
        from docwen_runtime.config import build_heading_cleanup_rules
        from docwen_runtime.config.loader import ConfigLoader

        loader = ConfigLoader(base_dir=PROJECT_CONFIGS)
        snapshot = loader.config.as_dict()
        rules = build_heading_cleanup_rules(snapshot)
        schemes = snapshot["numbering"]["add"]["schemes"]
        expected = {
            f"scheme:{scheme_id}:level_{level}"
            for scheme_id, scheme in schemes.items()
            if scheme.get("enabled", True) is True
            for level in range(1, 10)
            if isinstance(scheme.get(f"level_{level}"), dict) and scheme[f"level_{level}"].get("format")
        }
        assert {rule[0] for rule in rules} == expected
        assert isinstance(rules, tuple)
        assert not hasattr(heading_numbering, "_INJECTED_RULES")

    @pytest.mark.parametrize("newline", ["\n", "\r\n"], ids=["lf", "crlf"])
    def test_retired_cleanup_rule_override_is_quarantined(self, tmp_path, newline) -> None:
        from docwen_runtime.config.loader import ConfigLoader

        user_dir = tmp_path / "user"
        user_cleanup = user_dir / "numbering" / "cleanup.toml"
        user_cleanup.parent.mkdir(parents=True)
        original = (
            """
[settings]
order = ["arabic_separator"]

[[rules]]
id = "arabic_separator"
enabled = false
pattern = "^USER$"
level = 3
""".strip()
            + "\n"
        )
        original_bytes = original.replace("\n", newline).encode("utf-8")
        user_cleanup.write_bytes(original_bytes)

        loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=user_dir)
        cleanup = loader.config.as_dict()["numbering"]["cleanup"]

        assert cleanup["settings"]["include_handwritten"] is False
        assert "rules" not in cleanup
        assert not user_cleanup.exists()
        backups = list(user_cleanup.parent.glob("cleanup.toml.bak_schema_failed_*"))
        assert len(backups) == 1
        assert backups[0].read_bytes() == original_bytes
        loader.reload()
        assert list(user_cleanup.parent.glob("cleanup.toml.bak_schema_failed_*")) == backups
        assert backups[0].read_bytes() == original_bytes

    @pytest.mark.parametrize("saved_value", [True, False])
    def test_cleanup_recovery_requires_explicit_user_value_and_retains_backup(self, tmp_path, saved_value) -> None:
        from docwen_runtime.config.loader import ConfigLoader

        user_dir = tmp_path / "user"
        directory = user_dir / "numbering"
        directory.mkdir(parents=True)
        old = directory / "cleanup.toml.bak_schema_failed_20260101_000000_000001"
        latest = directory / "cleanup.toml.bak_schema_failed_20260102_000000_000001"
        original = b'[[rules]]\nid="private-custom-rule"\npattern="^PRIVATE: "\nlevel=1\n'
        old.write_bytes(original)
        latest.write_bytes(original)
        # An unrelated backup or malformed filename never becomes a locator.
        (directory / "add.toml.bak_schema_failed_20260103_000000_000001").write_bytes(original)
        (directory / "cleanup.toml.bak_schema_failed_private-title").write_bytes(original)
        loader = ConfigLoader(
            base_dir=PROJECT_CONFIGS,
            user_dir=user_dir,
            runtime_overrides={"numbering": {"cleanup": {"settings": {"include_handwritten": False}}}},
        )
        [notice] = loader.recovery_diagnostics
        assert latest.name in notice.message and old.name not in notice.message
        assert str(user_dir) not in notice.message and "PRIVATE" not in notice.message
        assert not (directory / "cleanup.toml").exists()
        loader.reload()
        assert loader.recovery_diagnostics[0].code == "CONFIG-HEADING-CLEANUP-RECOVERY"

        assert loader.set_value("numbering.cleanup.settings.include_handwritten", saved_value)
        assert loader.recovery_diagnostics == ()
        restarted = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=user_dir)
        assert restarted.config.numbering.cleanup.settings.include_handwritten is saved_value
        assert restarted.recovery_diagnostics == ()
        assert old.read_bytes() == latest.read_bytes() == original

    def test_unrelated_cleanup_backup_does_not_create_a_recovery_notice(self, tmp_path) -> None:
        from docwen_runtime.config.loader import ConfigLoader

        directory = tmp_path / "numbering"
        directory.mkdir()
        (directory / "cleanup.toml.bak_parse_failed_20260101_000000_000001").write_bytes(b"[broken")
        (directory / "cleanup.toml.bak_schema_failed_20260101_000000_000001").mkdir()
        assert ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path).recovery_diagnostics == ()

    def test_optional_recovery_listing_failure_does_not_block_known_config_reads(self, tmp_path, monkeypatch) -> None:
        from docwen_runtime.config.loader import ConfigLoader

        directory = tmp_path / "numbering"
        directory.mkdir()
        cleanup = directory / "cleanup.toml"
        cleanup.write_text("# Valid sparse override, without acknowledgement\n", encoding="utf-8")
        original_iterdir = Path.iterdir

        def denied_listing(path):
            if path == directory:
                raise PermissionError("directory can be searched, but not listed")
            return original_iterdir(path)

        monkeypatch.setattr(Path, "iterdir", denied_listing)
        loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path)
        assert loader.config_state_trusted
        assert loader.config.numbering.cleanup.settings.include_handwritten is False
        assert loader.recovery_diagnostics == ()
        assert cleanup.read_text(encoding="utf-8").startswith("# Valid sparse")

    def test_handwritten_cleanup_setting_can_be_overridden(self, tmp_path) -> None:
        from docwen_runtime.config.loader import ConfigLoader

        user_dir = tmp_path / "user"
        user_cleanup = user_dir / "numbering" / "cleanup.toml"
        user_cleanup.parent.mkdir(parents=True)
        user_cleanup.write_text("[settings]\ninclude_handwritten = true\n", encoding="utf-8")

        loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=user_dir)

        assert loader.config.as_dict()["numbering"]["cleanup"]["settings"]["include_handwritten"] is True

    def test_config_tree_attribute_access(self) -> None:
        from docwen_runtime.config.loader import DocWenConfig

        cfg = DocWenConfig({"a": {"b": 42}, "c": "hello"})
        assert cfg.a.b == 42
        assert cfg.c == "hello"
        with pytest.raises(AttributeError):
            _ = cfg.nonexistent

    def test_config_as_dict_returns_deep_copy(self) -> None:
        from docwen_runtime.config.loader import DocWenConfig

        cfg = DocWenConfig({"a": {"b": 42}})
        d1 = cfg.as_dict()
        d2 = cfg.as_dict()
        d1["a"]["b"] = 99
        assert d2["a"]["b"] == 42
        assert d1 is not d2


class TestConfigReset:
    """Reset single file — delete user override to reveal base defaults."""

    def test_reset_file_deletes_user_override(self, tmp_path):
        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)
        (base_dir / "gui.toml").write_text('[window]\ndefault_mode = "single"\n', encoding="utf-8")
        (user_dir / "gui.toml").parent.mkdir(parents=True, exist_ok=True)
        (user_dir / "gui.toml").write_text('[window]\ndefault_mode = "batch"\n', encoding="utf-8")

        from docwen_runtime.config.loader import ConfigLoader

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        assert loader.config.gui.window.default_mode == "batch"

        result = loader.reset_file("gui.toml")
        assert result is True
        assert loader.config.gui.window.default_mode == "single"
        assert not (user_dir / "gui.toml").exists()

    def test_reset_file_missing_user_file_is_ok(self, tmp_path):
        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)

        from docwen_runtime.config.loader import ConfigLoader

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        assert loader.reset_file("gui.toml") is True

    def test_reset_excluded_files_are_not_reset(self, tmp_path):
        from docwen_runtime.config.loader import RESET_EXCLUDED, ConfigLoader

        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        for excluded in RESET_EXCLUDED:
            result = loader.reset_file(excluded)
            assert result is False, f"RESET_EXCLUDED file {excluded!r} must not be resettable"

    def test_reset_unknown_file_returns_false(self, tmp_path):
        from docwen_runtime.config.loader import ConfigLoader

        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        assert loader.reset_file("nonexistent.toml") is False

    def test_reset_unknown_group_returns_false(self, tmp_path):
        from docwen_runtime.config.loader import ConfigLoader

        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        assert loader.reset_group("nonexistent") is False

    def test_reset_group_middle_unlink_failure_restores_all_preimages(self, tmp_path, monkeypatch):
        from docwen_runtime.config.loader import ConfigLoader
        from docwen_runtime.config.registry import reset_plan_for_group

        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)

        plan = reset_plan_for_group("conversion_defaults")
        assert len(plan.files) >= 3
        preimages: dict[str, bytes] = {}
        for index, rel_path in enumerate(plan.files[:3]):
            user_path = user_dir / rel_path
            user_path.parent.mkdir(parents=True, exist_ok=True)
            user_path.write_text(f"# preimage {index}\n", encoding="utf-8")
            preimages[rel_path] = user_path.read_bytes()

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        original_unlink = Path.unlink
        unlink_count = 0
        reset_targets = {user_dir / rel_path for rel_path in preimages}

        def fail_second_unlink(path: Path, *args, **kwargs) -> None:
            nonlocal unlink_count
            if path in reset_targets:
                unlink_count += 1
                if unlink_count == 2:
                    raise OSError("simulated middle-file failure")
            original_unlink(path, *args, **kwargs)

        monkeypatch.setattr(Path, "unlink", fail_second_unlink)

        assert loader.reset_group("conversion_defaults") is False
        assert unlink_count == 2
        for rel_path, preimage in preimages.items():
            assert (user_dir / rel_path).read_bytes() == preimage

    def test_text_reset_reload_failure_restores_all_dotted_file_preimages(
        self,
        tmp_path,
        monkeypatch,
    ):
        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)
        (base_dir / "text.toml").write_text(
            'remove_numbering = false\nadd_numbering = false\nnumbering_scheme = "base"\n',
            encoding="utf-8",
        )
        (base_dir / "gui.toml").write_text(
            '[template]\nmd_default_template = "docx"\n',
            encoding="utf-8",
        )
        (base_dir / "numbering" / "add.toml").write_text(
            '[settings]\ndefault_scheme = "base"\n',
            encoding="utf-8",
        )
        (user_dir / "numbering").mkdir(parents=True)
        (user_dir / "text.toml").write_text(
            'remove_numbering = true\nadd_numbering = true\nnumbering_scheme = "custom"\n',
            encoding="utf-8",
        )
        (user_dir / "gui.toml").write_text(
            '[template]\nmd_default_template = "xlsx"\n',
            encoding="utf-8",
        )
        (user_dir / "numbering" / "add.toml").write_text(
            '[settings]\ndefault_scheme = "custom"\n',
            encoding="utf-8",
        )

        from docwen_runtime.config.loader import ConfigLoader

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        original_reload = loader.reload
        reload_count = 0

        def fail_once_then_reload() -> None:
            nonlocal reload_count
            reload_count += 1
            if reload_count == 1:
                raise OSError("simulated transient reset reload failure")
            original_reload()

        monkeypatch.setattr(loader, "reload", fail_once_then_reload)

        assert loader.reset_group("text") is False
        assert reload_count == 2
        assert loader.config.text.remove_numbering is True
        assert loader.config.text.add_numbering is True
        assert loader.config.text.numbering_scheme == "custom"
        assert loader.config.gui.template.md_default_template == "xlsx"
        assert loader.config.numbering.add.settings.default_scheme == "custom"

    def test_reset_all_middle_unlink_failure_restores_disk_and_cache(self, tmp_path, monkeypatch):
        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)
        (base_dir / "gui.toml").write_text(
            '[window]\ndefault_mode = "single"\n',
            encoding="utf-8",
        )
        (base_dir / "output.toml").write_text(
            '[directory]\nmode = "source"\n',
            encoding="utf-8",
        )
        (base_dir / "link.toml").write_text(
            '[format]\nimage_link_style = "wiki_embed"\n',
            encoding="utf-8",
        )
        (user_dir / "gui.toml").write_text(
            '[window]\ndefault_mode = "batch"\n',
            encoding="utf-8",
        )
        (user_dir / "output.toml").write_text(
            '[directory]\nmode = "custom"\n',
            encoding="utf-8",
        )
        (user_dir / "link.toml").write_text(
            '[format]\nimage_link_style = "markdown_link"\n',
            encoding="utf-8",
        )

        from docwen_runtime.config.loader import ConfigLoader

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        original_unlink = Path.unlink
        failed = False

        def fail_output_owner(path: Path, *args, **kwargs) -> None:
            nonlocal failed
            if path == user_dir / "output.toml" and not failed:
                failed = True
                raise OSError("simulated output reset failure")
            original_unlink(path, *args, **kwargs)

        monkeypatch.setattr(Path, "unlink", fail_output_owner)

        assert loader.reset_all() is False
        assert failed is True
        assert loader.config.gui.window.default_mode == "batch"
        assert loader.config.output.directory.mode == "custom"
        assert loader.config.link.format.image_link_style == "markdown_link"
        assert (user_dir / "gui.toml").exists()
        assert (user_dir / "output.toml").exists()
        assert (user_dir / "link.toml").exists()

    def test_reset_proofread_group_preserves_curated_user_dictionaries(self, tmp_path):
        from docwen_runtime.config.loader import ConfigLoader

        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)
        (base_dir / "proofread" / "engine.toml").write_text(
            "enable_symbol_pairing = true\n",
            encoding="utf-8",
        )
        (base_dir / "proofread" / "skip.toml").write_text(
            "code_blocks = true\nquote_blocks = false\nlog_skipped = true\n",
            encoding="utf-8",
        )
        (user_dir / "proofread").mkdir(parents=True)
        (user_dir / "proofread" / "engine.toml").write_text(
            "enable_symbol_pairing = false\n",
            encoding="utf-8",
        )
        (user_dir / "proofread" / "typos.toml").write_text(
            '[entries]\nteh = ["the"]\n',
            encoding="utf-8",
        )
        (user_dir / "proofread" / "sensitive_words.toml").write_text(
            'words = ["keep-me"]\n',
            encoding="utf-8",
        )
        (user_dir / "proofread" / "skip.toml").write_text(
            "code_blocks = false\nlog_skipped = false\n",
            encoding="utf-8",
        )
        (user_dir / "proofread" / "pairs.toml").write_text(
            'items = [["<", ">"]]\n',
            encoding="utf-8",
        )
        (user_dir / "proofread" / "symbol_map.toml").write_text(
            '[entries]\n"!" = ["！"]\n',
            encoding="utf-8",
        )

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        assert loader.config.proofread.engine.enable_symbol_pairing is False

        assert loader.reset_group("proofread") is True

        assert loader.config.proofread.engine.enable_symbol_pairing is True
        assert (user_dir / "proofread" / "engine.toml").read_text(encoding="utf-8").strip() == ""
        assert loader.config.proofread.skip.code_blocks is True
        assert loader.config.proofread.skip.log_skipped is False
        assert loader.config.proofread.pairs.items == [["<", ">"]]
        assert loader.config.proofread.symbol_map.entries.as_dict() == {"!": ["！"]}
        assert (user_dir / "proofread" / "pairs.toml").exists()
        assert (user_dir / "proofread" / "symbol_map.toml").exists()
        assert (user_dir / "proofread" / "typos.toml").exists()
        assert (user_dir / "proofread" / "sensitive_words.toml").exists()

    def test_reset_all_resets_pairs_but_byte_preserves_curated_dictionaries(self, tmp_path):
        from docwen_runtime.config.loader import ConfigLoader

        user_dir = tmp_path / "user"
        loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=user_dir)
        assert loader.set_value("proofread.pairs.items", [["<", ">"]]) is True
        assert loader.set_value("proofread.symbol_map.entries.!", ["！"]) is True
        assert loader.set_value("proofread.typos.entries.correct", ["mistkae"]) is True
        assert loader.set_value("proofread.sensitive_words.entries.secret", ["allowed"]) is True

        protected_paths = (
            user_dir / "proofread" / "symbol_map.toml",
            user_dir / "proofread" / "typos.toml",
            user_dir / "proofread" / "sensitive_words.toml",
        )
        protected_bytes = {path: path.read_bytes() for path in protected_paths}

        assert loader.reset_all() is True

        assert not (user_dir / "proofread" / "pairs.toml").exists()
        assert loader.config.proofread.pairs.items != [["<", ">"]]
        assert {path: path.read_bytes() for path in protected_paths} == protected_bytes
        proofread = loader.config.as_dict()["proofread"]
        assert proofread["symbol_map"]["entries"]["!"] == ["！"]
        assert proofread["typos"]["entries"]["correct"] == ["mistkae"]
        assert proofread["sensitive_words"]["entries"]["secret"] == ["allowed"]

    def test_reset_section_deletes_user_override(self, tmp_path):
        base_dir = tmp_path / "base"
        user_dir = tmp_path / "user"
        base_dir.mkdir()
        user_dir.mkdir()
        write_minimal_base_config_tree(base_dir)
        (base_dir / "link.toml").write_text('[format]\nimage_link_style = "wiki_embed"\n', encoding="utf-8")
        (user_dir / "link.toml").parent.mkdir(parents=True, exist_ok=True)
        (user_dir / "link.toml").write_text('[format]\nimage_link_style = "markdown_link"\n', encoding="utf-8")

        from docwen_runtime.config.loader import ConfigLoader

        loader = ConfigLoader(base_dir=base_dir, user_dir=user_dir)
        assert loader.config.link.format.image_link_style == "markdown_link"

        assert loader.reset_section("link") is True
        assert not (user_dir / "link.toml").exists()
        assert loader.config.link.format.image_link_style == "wiki_embed"
