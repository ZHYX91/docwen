"""The language option describes its bounded effects in real CLI help."""

from __future__ import annotations

import os
import subprocess
import sys
import tomllib
from argparse import Namespace
from pathlib import Path

import pytest

from docwen_application.runtime_capability_catalog import RuntimeRoute
from docwen_cli import i18n
from docwen_cli.commands.execution_request import project_request_options
from docwen_cli.main import main
from docwen_cli.parser import get_available_locale_codes
from docwen_core.text import LOCALE_TO_OCR_LANGUAGE, resolve_ocr_language

pytestmark = pytest.mark.unit
ROOT = Path(__file__).resolve().parents[4]
CHINESE_BRANDS = {"zh_CN": "DocWen · 博文简记", "zh_TW": "DocWen · 博文簡記"}


def _catalog_help(locale: str) -> str:
    with (ROOT / "i18n" / "locales" / f"{locale}.toml").open("rb") as stream:
        return tomllib.load(stream)["cli"]["help"]["lang"]


@pytest.fixture(autouse=True)
def _restore_locale():
    previous = i18n.get_cli_locale()
    yield
    i18n.init_cli_locale(previous)


@pytest.mark.parametrize("locale", get_available_locale_codes())
def test_language_help_has_matching_runtime_and_standalone_copy(locale, monkeypatch):
    expected = _catalog_help(locale)
    i18n.init_cli_locale(locale)
    assert i18n.cli_t("cli.help.lang") == expected
    monkeypatch.setattr(i18n, "_get_runtime_i18n", lambda: None)
    assert i18n.cli_t("cli.help.lang") == expected
    assert "OCR" in expected


@pytest.mark.parametrize("locale", CHINESE_BRANDS)
def test_chinese_brand_matches_in_standalone_help(locale, monkeypatch):
    i18n.init_cli_locale(locale)
    description = i18n.cli_t("cli.description")
    assert description.startswith(CHINESE_BRANDS[locale])
    monkeypatch.setattr(i18n, "_get_runtime_i18n", lambda: None)
    assert i18n.cli_t("cli.description") == description
    assert i18n.cli_t("common.app_name") == CHINESE_BRANDS[locale]


@pytest.mark.parametrize("locale", get_available_locale_codes())
@pytest.mark.parametrize("command", [[], ["convert"]], ids=["root", "convert"])
def test_real_cli_help_renders_the_requested_language(locale, command, tmp_path):
    # Use the actual entry point in a fresh interpreter, loading this checkout.
    sources = sorted(str(path) for path in (ROOT / "packages").rglob("src") if path.is_dir())
    env = {
        **os.environ,
        "PYTHONPATH": os.pathsep.join([str(ROOT), *sources]),
        "PYTHONIOENCODING": "utf-8",
        "DOCWEN_DATA_DIR": str(tmp_path / "profile"),
    }
    result = subprocess.run(
        [
            sys.executable,
            "-c",
            "from docwen_cli.main import main; raise SystemExit(main())",
            *command,
            "--lang",
            locale,
            "--help",
        ],
        cwd=ROOT,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=30,
        check=False,
    )
    assert result.returncode == 0, result.stderr
    assert " ".join(_catalog_help(locale).split()) in " ".join(result.stdout.split())
    assert "Override interface language" not in result.stdout
    if not command and locale in CHINESE_BRANDS:
        assert CHINESE_BRANDS[locale] in result.stdout


def test_cached_parent_help_follows_repeated_entry_point_language_changes(capsys):
    for locale in ("en_US", "zh_CN", "ar_SA", "en_US"):
        assert main(["convert", "--lang", locale, "--help"]) == 0
        output = capsys.readouterr().out
        normalized = " ".join(output.split())
        assert " ".join(_catalog_help(locale).split()) in normalized
        for key in ("json", "timeout", "detected_format", "overwrite", "dry_run"):
            assert " ".join(i18n.cli_t(f"cli.help.{key}", seconds=600).split()) in normalized


@pytest.mark.parametrize("locale", get_available_locale_codes())
def test_language_option_reaches_supported_tasks_and_only_influences_auto_ocr(locale):
    args = Namespace(command="convert", lang=locale)

    def project(*keys: str):
        route = RuntimeRoute("test", "conversion", "docx", "document", "md", "", True, "available", keys)
        return project_request_options(args, {}, route, source_format="docx")

    aware = project("locale", "ocr_language")
    unaware = project("ocr_language")
    assert aware["locale"] == locale
    assert "locale" not in unaware
    assert "ocr_language" not in aware
    assert "ocr_language" not in unaware

    assert resolve_ocr_language("auto", aware["locale"]) == LOCALE_TO_OCR_LANGUAGE.get(locale, "chinese")
    assert resolve_ocr_language("english", aware["locale"]) == "english"


@pytest.mark.parametrize("locale", get_available_locale_codes())
def test_batch_help_and_stop_messages_follow_locale(locale, capsys):
    from docwen_application.execution_outcomes import stopped_result
    from docwen_cli.presenters.text_presenter import TextPresenter

    with (ROOT / "i18n" / "locales" / f"{locale}.toml").open("rb") as stream:
        catalog = tomllib.load(stream)["cli"]
    assert main(["batch", "convert", "--lang", locale, "--help"]) == 0
    help_text = " ".join(capsys.readouterr().out.split())
    for key in ("jobs", "continue_on_error", "timeout", "detected_format", "overwrite", "dry_run"):
        assert " ".join(catalog["help"][key].format(seconds=1800).split()) in help_text
    results = [
        stopped_result("before", reason="previous_failure"),
        stopped_result("expired", reason="timeout"),
        stopped_result("waiting", reason="interrupted"),
        stopped_result("active", reason="interrupted", unconfirmed=True),
    ]
    TextPresenter().present_batch(results)
    output = capsys.readouterr()
    assert catalog["result"]["summary"].format(total=4, success=0, failed=0) in output.out
    assert catalog["result"]["not_started"].format(count=3) in output.out
    assert catalog["result"]["unconfirmed_count"].format(count=1) in output.out
    for key in ("previous_failure", "timeout", "interrupted", "unconfirmed"):
        assert catalog["result"][key] in output.err


@pytest.mark.parametrize("locale", get_available_locale_codes())
def test_non_execution_help_and_inspection_use_the_same_locale(locale, capsys, tmp_path):
    with (ROOT / "i18n" / "locales" / f"{locale}.toml").open("rb") as stream:
        catalog = tomllib.load(stream)["cli"]
    assert main(["--lang", locale, "--help"]) == 0
    output = " ".join(capsys.readouterr().out.split())
    for key in ("show_help", "info", "resources", "schema", "gui", "serve", "options", "positional"):
        assert " ".join(catalog["help"][key].split()) in output

    from docwen_cli.commands.inspect import execute_inspect

    source = tmp_path / "example.md"
    source.write_text("# Title", encoding="utf-8")
    assert execute_inspect(Namespace(file=str(source))) == 0
    inspected = capsys.readouterr().out
    for key in ("actual_format", "actual_category", "relation", "supported", "admission"):
        assert catalog["messages"][key] in inspected
    assert execute_inspect(Namespace(file=str(tmp_path / "missing.txt"))) == 2
    assert catalog["messages"]["missing_file"] in capsys.readouterr().err


def test_localized_gui_failure_keeps_json_protocol(capsys):
    import json

    assert main(["gui", "status", "--lang", "de_DE"]) != 0
    assert "GUI-Steuerung in dieser CLI nicht verfügbar" in capsys.readouterr().err
    assert main(["gui", "status", "--lang", "de_DE", "--json"]) != 0
    output = capsys.readouterr()
    assert not output.err
    assert json.loads(output.out)["error"]["code"] == "capability_unavailable"


def test_destination_preflight_translates_only_human_output(tmp_path, capsys):
    import json

    output = tmp_path / "existing.docx"
    output.write_bytes(b"original")
    argv = ["convert", str(tmp_path / "example.md"), "--to", "docx", "--output", str(output), "--lang", "fr_FR"]
    assert main(argv) != 0
    assert "La destination existe déjà" in capsys.readouterr().err
    assert main([*argv, "--json"]) != 0
    failure = json.loads(capsys.readouterr().out)["error"]
    assert failure["code"] == "output_exists"
    assert "Output target already exists" in failure["message"]
    assert output.read_bytes() == b"original"
