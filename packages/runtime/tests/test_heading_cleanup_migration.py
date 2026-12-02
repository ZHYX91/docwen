"""Real shipped rules and safe upgrade of an exact legacy user override."""

from __future__ import annotations

import tomllib
from pathlib import Path

import pytest

from docwen_core.text.heading_numbering import strip_heading_prefix
from docwen_runtime.config import ConfigLoader, build_heading_cleanup_rules
from docwen_runtime.config.validation import ConfigSemanticError

pytestmark = pytest.mark.contract
PROJECT_CONFIGS = Path(__file__).resolve().parents[3] / "configs"
LEGACY_PATTERN = r"^[\u2460-\u32BF\u2776-\u277F\u24EB-\u24F4\u24F5-\u24FE\u3220-\u3229]"


def _legacy_profile(
    tmp_path: Path, *, enabled: bool = True, system: bool = True, pattern: str = LEGACY_PATTERN
) -> Path:
    path = tmp_path / "user" / "numbering" / "cleanup.toml"
    path.parent.mkdir(parents=True)
    text = (
        '[settings]\norder = ["circled", "custom"]\n'
        "[[rules]]\nid = 'circled'\n"
        f"pattern = '{pattern}'\nenabled = {str(enabled).lower()}\nis_system = {str(system).lower()}\nlevel = 4\n"
        "[[rules]]\nid = 'custom'\npattern = '^NOTE: '\nis_system = false\nlevel = 2\n"
        "[custom_preferences]\nlabel = '保持 / テスト'\n"
    )
    path.write_bytes(text.replace("\n", "\r\n").encode())
    return path


@pytest.mark.parametrize("title", ["テストタイトル", "あいうえお", "ㄅ注音", "㈱会社", "Ⓐ appendix", "✓確認", "⣿点字"])
def test_shipped_cleanup_preserves_nonnumeric_heading_content(tmp_path: Path, title: str) -> None:
    loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path / "user")
    rules = build_heading_cleanup_rules(loader.config.as_dict())
    assert strip_heading_prefix(title, rules=rules) == ("", title)
    assert not (tmp_path / "user" / "numbering" / "cleanup.toml").exists()


@pytest.mark.parametrize(
    "label",
    ["①", "⑳", "⑴", "⒇", "⒈", "⒛", "⓪", "⓴", "⓵", "⓿", "❶", "➉", "➓", "㈠", "㈩", "㉑", "㉟", "㊀", "㊉", "㊱", "㊿"],
)
def test_shipped_cleanup_still_removes_enclosed_numeric_labels(tmp_path: Path, label: str) -> None:
    loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=tmp_path / "user")
    assert strip_heading_prefix(label + "Heading", rules=build_heading_cleanup_rules(loader.config.as_dict())) == (
        label,
        "Heading",
    )


@pytest.mark.parametrize("enabled", [True, False])
def test_exact_legacy_rule_migrates_once_and_keeps_user_choices(tmp_path: Path, enabled: bool) -> None:
    path = _legacy_profile(tmp_path, enabled=enabled)
    before = tomllib.loads(path.read_text())
    loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=path.parent.parent)
    after = tomllib.loads(path.read_text())
    assert after["rules"][0]["pattern"] != LEGACY_PATTERN
    expected = before
    expected["rules"][0]["pattern"] = after["rules"][0]["pattern"]
    assert after == expected
    assert strip_heading_prefix("テストタイトル", rules=build_heading_cleanup_rules(loader.config.as_dict())) == (
        "",
        "テストタイトル",
    )
    saved = path.read_bytes()
    loader.reload()
    assert path.read_bytes() == saved
    reopened = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=path.parent.parent)
    assert reopened.config.as_dict()["numbering"]["cleanup"] == loader.config.as_dict()["numbering"]["cleanup"]


@pytest.mark.parametrize(("system", "pattern"), [(False, LEGACY_PATTERN), (True, r"^USER: ")])
def test_custom_or_edited_rule_is_not_rewritten(tmp_path: Path, system: bool, pattern: str) -> None:
    path = _legacy_profile(tmp_path, system=system, pattern=pattern)
    before = path.read_bytes()
    loader = ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=path.parent.parent)
    rule = next(r for r in loader.config.as_dict()["numbering"]["cleanup"]["rules"] if r["id"] == "circled")
    assert rule["pattern"] == pattern
    assert path.read_bytes() == before


def test_invalid_runtime_override_does_not_persist_migration(tmp_path: Path) -> None:
    path = _legacy_profile(tmp_path)
    before = path.read_bytes()
    with pytest.raises(ConfigSemanticError):
        ConfigLoader(
            base_dir=PROJECT_CONFIGS,
            user_dir=path.parent.parent,
            runtime_overrides={"text": {"remove_numbering": "invalid"}},
        )
    assert path.read_bytes() == before


def test_atomic_migration_failure_preserves_original_for_retry(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from docwen_runtime import toml_io

    path = _legacy_profile(tmp_path)
    before = path.read_bytes()
    replace = toml_io.os.replace

    def fail_replace(source, destination):
        if Path(destination) == path:
            raise OSError("injected migration publication failure")
        return replace(source, destination)

    with monkeypatch.context() as patch:
        patch.setattr(toml_io.os, "replace", fail_replace)
        with pytest.raises(OSError, match="injected migration publication failure"):
            ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=path.parent.parent)
    assert path.read_bytes() == before
    ConfigLoader(base_dir=PROJECT_CONFIGS, user_dir=path.parent.parent)
    assert tomllib.loads(path.read_text())["rules"][0]["pattern"] != LEGACY_PATTERN
