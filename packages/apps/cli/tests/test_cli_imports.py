"""CLI package version, public imports, and command module loading."""

import pytest

from docwen_core.version import PRODUCT_VERSION

pytestmark = pytest.mark.unit


def test_cli_importable() -> None:
    """docwen_cli should be importable."""
    import docwen_cli

    assert docwen_cli.__version__ == PRODUCT_VERSION


def test_exit_codes_importable() -> None:
    from docwen_cli.exit_codes import ExitCode

    assert ExitCode.OK == 0
    assert ExitCode.INTERNAL_ERROR == 1
    assert ExitCode.INVALID_INPUT == 2
    assert ExitCode.CANCELLED == 130


def test_parser_importable() -> None:
    from docwen_cli.parser import get_available_locale_codes, get_common_parser

    assert callable(get_common_parser)
    codes = get_available_locale_codes()
    assert "zh_CN" in codes
    assert "en_US" in codes


def test_utils_importable() -> None:
    from docwen_cli.utils import expand_paths, validate_files

    assert callable(expand_paths)
    assert callable(validate_files)


def test_i18n_importable() -> None:
    from docwen_cli.i18n import cli_t, init_cli_locale

    assert callable(cli_t)
    assert callable(init_cli_locale)


def test_presenters_importable() -> None:
    from docwen_cli.presenters.json_presenter import JsonPresenter
    from docwen_cli.presenters.text_presenter import TextPresenter

    assert TextPresenter
    assert JsonPresenter


def test_commands_importable() -> None:
    """All command modules should be importable."""
    from importlib import import_module
    from pkgutil import iter_modules

    from docwen_cli import commands

    module_names = [module.name for module in iter_modules(commands.__path__, commands.__name__ + ".")]
    assert module_names
    for module_name in module_names:
        import_module(module_name)


def test_main_importable() -> None:
    from docwen_cli.main import (
        main,
        pre_parse_lang,
    )

    assert callable(main)
    assert callable(pre_parse_lang)
