"""Protocol 3 execution command tree and argument descriptions."""

from __future__ import annotations

import argparse
from typing import Any

from docwen_application.postprocessing import PROOFREAD_DOCUMENT_TARGETS
from docwen_cli.commands.execution_options import (
    CHECK_CHOICES,
    HEADING_MERGE_MODE_CHOICES,
    HEADING_NUMBERING_RENDER_MODE_CHOICES,
    IMAGE_LINK_STYLE_CHOICES,
    IMAGE_MODE_CHOICES,
    OCR_LANGUAGE_CHOICES,
    OCR_PLACEMENT_CHOICES,
    TABLE_MERGE_STRATEGY_CHOICES,
)
from docwen_cli.i18n import cli_t
from docwen_cli.parser import bounded_integer, get_common_parser
from docwen_core.options import TABLE_MERGE_MODES


def _leaf(subparsers: Any, name: str, help_text: str) -> argparse.ArgumentParser:
    return subparsers.add_parser(name, parents=[get_common_parser()], help=help_text)


def _add_timeout(parser: argparse.ArgumentParser, default: int) -> None:
    parser.add_argument(
        "--timeout",
        type=bounded_integer(1, 1800, label="timeout"),
        default=default,
        metavar="SECONDS",
        help=cli_t("cli.help.timeout", seconds=default),
    )


def _add_admission_control(parser: argparse.ArgumentParser) -> None:
    parser.add_argument(
        "--use-detected-format",
        action="store_true",
        help=cli_t("cli.help.detected_format"),
    )


def _add_write_controls(parser: argparse.ArgumentParser, *, timeout: int = 600) -> None:
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help=cli_t("cli.help.overwrite"),
    )
    parser.add_argument("--dry-run", action="store_true", help=cli_t("cli.help.dry_run"))
    _add_admission_control(parser)
    _add_timeout(parser, timeout)


def _add_convert_options(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--template", metavar="ID", help=cli_t("cli.help.template"))
    parser.add_argument("--optimization", metavar="ID")
    parser.add_argument(
        "--proofread",
        action="store_true",
        help=cli_t("cli.help.proofread", targets=", ".join(sorted(PROOFREAD_DOCUMENT_TARGETS))),
    )
    parser.add_argument(
        "--check",
        action="append",
        choices=sorted(CHECK_CHOICES),
        help=cli_t("cli.help.checks"),
    )
    extraction = parser.add_mutually_exclusive_group()
    extraction.add_argument("--extract-img", action="store_true")
    extraction.add_argument("--no-extract-img", action="store_true")
    parser.add_argument("--ocr", action="store_true")
    parser.add_argument(
        "--recognize-tables",
        action=argparse.BooleanOptionalAction,
        default=None,
        help=cli_t("cli.help.tables"),
    )
    parser.add_argument("--ocr-language", choices=sorted(OCR_LANGUAGE_CHOICES))
    parser.add_argument("--image-mode", choices=sorted(IMAGE_MODE_CHOICES))
    parser.add_argument("--image-link-style", choices=sorted(IMAGE_LINK_STYLE_CHOICES))
    parser.add_argument("--table-merge-strategy", choices=sorted(TABLE_MERGE_STRATEGY_CHOICES))
    parser.add_argument("--ocr-placement", choices=sorted(OCR_PLACEMENT_CHOICES))
    parser.add_argument("--clean-numbering", choices=["default", "remove", "keep"])
    parser.add_argument("--add-numbering")
    parser.add_argument("--heading-merge-mode", choices=sorted(HEADING_MERGE_MODE_CHOICES))
    parser.add_argument(
        "--heading-numbering-render-mode",
        choices=sorted(HEADING_NUMBERING_RENDER_MODE_CHOICES),
    )
    parser.add_argument("--spreadsheet-password-prompt", action="store_true")
    parser.add_argument("--allow-spreadsheet-protection-loss", action="store_true")


def register_execution_parsers(subparsers: Any) -> None:
    """Register every protocol 3 execution domain."""

    convert = _leaf(subparsers, "convert", cli_t("cli.actions.convert"))
    convert.add_argument("file")
    convert.add_argument("--to", required=True, metavar="FORMAT")
    destination = convert.add_mutually_exclusive_group(required=True)
    destination.add_argument(
        "--output",
        metavar="PATH",
        help=cli_t("cli.help.output_file"),
    )
    destination.add_argument("--output-dir", metavar="DIR", help=cli_t("cli.help.output_dir"))
    _add_convert_options(convert)
    _add_write_controls(convert)

    validate = _leaf(
        subparsers,
        "validate",
        cli_t("cli.actions.validate"),
    )
    validate.add_argument("file")
    validate.add_argument("--check", action="append", choices=sorted(CHECK_CHOICES))
    validate.add_argument("--report", metavar="PATH")
    _add_admission_control(validate)
    _add_timeout(validate, 30)

    number = _leaf(subparsers, "number", cli_t("cli.actions.number"))
    number_sub = number.add_subparsers(dest="number_command", required=True)
    markdown = _leaf(number_sub, "markdown", cli_t("cli.help.operation"))
    markdown.add_argument("file")
    markdown.add_argument(
        "--operation",
        choices=("add", "remove"),
        required=True,
        help=cli_t("cli.help.operation"),
    )
    destination = markdown.add_mutually_exclusive_group(required=True)
    destination.add_argument("--output", metavar="PATH")
    destination.add_argument("--in-place", action="store_true")
    markdown.add_argument(
        "--scheme",
        help=cli_t("cli.help.scheme"),
    )
    _add_write_controls(markdown)

    merge = _leaf(subparsers, "merge", cli_t("cli.actions.merge"))
    merge_sub = merge.add_subparsers(dest="merge_command", required=True)
    pdf = _leaf(merge_sub, "pdf", cli_t("cli.actions.pdf"))
    pdf.add_argument("files", nargs="+")
    pdf.add_argument("--output", required=True, metavar="PATH")
    _add_write_controls(pdf)
    tables = _leaf(merge_sub, "tables", cli_t("cli.actions.tables"))
    tables.add_argument("files", nargs="+")
    tables.add_argument("--output", required=True, metavar="PATH")
    tables.add_argument("--mode", choices=TABLE_MERGE_MODES)
    _add_write_controls(tables)
    images = _leaf(merge_sub, "images", cli_t("cli.actions.images"))
    images.add_argument("files", nargs="+")
    images.add_argument("--output", required=True, metavar="PATH")
    images.add_argument("--keep-alpha", action="store_true")
    _add_write_controls(images)

    split = _leaf(subparsers, "split", cli_t("cli.actions.split"))
    split_sub = split.add_subparsers(dest="split_command", required=True)
    split_pdf = _leaf(split_sub, "pdf", cli_t("cli.actions.split_pdf"))
    split_pdf.add_argument("file")
    split_pdf.add_argument("--pages", required=True)
    split_pdf.add_argument("--output-dir", required=True, metavar="DIR")
    _add_write_controls(split_pdf)

    batch = _leaf(subparsers, "batch", cli_t("cli.actions.batch"))
    batch_sub = batch.add_subparsers(dest="batch_command", required=True)
    batch_convert = _leaf(batch_sub, "convert", cli_t("cli.actions.batch_convert"))
    batch_convert.add_argument("files", nargs="+")
    batch_convert.add_argument("--to", required=True, metavar="FORMAT")
    batch_convert.add_argument("--output-dir", required=True, metavar="DIR")
    _add_convert_options(batch_convert)
    _add_batch_controls(batch_convert)
    batch_validate = _leaf(
        batch_sub,
        "validate",
        cli_t("cli.actions.batch_validate"),
    )
    batch_validate.add_argument("files", nargs="+")
    batch_validate.add_argument("--check", action="append", choices=sorted(CHECK_CHOICES))
    batch_validate.add_argument("--report-dir", metavar="DIR")
    _add_batch_controls(batch_validate)


def _add_batch_controls(parser: argparse.ArgumentParser) -> None:
    parser.add_argument("--jobs", type=bounded_integer(1, 32, label="jobs"), default=1, help=cli_t("cli.help.jobs"))
    parser.add_argument("--continue-on-error", action="store_true", help=cli_t("cli.help.continue_on_error"))
    parser.add_argument("--overwrite", action="store_true", help=cli_t("cli.help.overwrite"))
    parser.add_argument("--dry-run", action="store_true", help=cli_t("cli.help.dry_run"))
    _add_admission_control(parser)
    _add_timeout(parser, 1800)


__all__ = ["register_execution_parsers"]
