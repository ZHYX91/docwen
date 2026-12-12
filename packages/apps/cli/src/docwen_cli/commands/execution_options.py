"""Validation and option projection for protocol 3 execution commands."""

from __future__ import annotations

import argparse
import getpass
from collections.abc import Collection
from typing import Any

from docwen_application.postprocessing import PROOFREAD_DOCUMENT_TARGETS
from docwen_cli.options.to_markdown import build_to_markdown_options
from docwen_core.options import TABLE_MERGE_MODES, matches_option_enum
from docwen_core.page_selection import PageSelectionError, parse_pdf_split_input
from docwen_core.text import OCR_LANGUAGE_AUTO, OCR_LANGUAGE_MODELS
from docwen_runtime.templates import is_canonical_template_id

CHECK_CHOICES = frozenset({"punct", "typo", "symbol", "sensitive", "all", "none"})
HEADING_MERGE_MODE_CHOICES = frozenset({"punct_required", "always", "never"})
IMAGE_MODE_CHOICES = frozenset({"file", "base64", "embed", "omit"})
OCR_PLACEMENT_CHOICES = frozenset({"image_md", "main_md"})
OCR_LANGUAGE_CHOICES = frozenset({OCR_LANGUAGE_AUTO, *OCR_LANGUAGE_MODELS.keys()})
IMAGE_LINK_STYLE_CHOICES = frozenset({"wiki_embed", "wiki_link", "markdown_embed", "markdown_link"})
TABLE_MERGE_STRATEGY_CHOICES = frozenset({"fill", "empty", "marker"})
HEADING_NUMBERING_RENDER_MODE_CHOICES = frozenset({"text", "word_native"})


def _is_convert_command(args: argparse.Namespace) -> bool:
    return getattr(args, "command", "") == "convert" or (
        getattr(args, "command", "") == "batch" and getattr(args, "batch_command", "") == "convert"
    )


def validate_execution_options(
    args: argparse.Namespace,
) -> None:
    """Validate cross-option value constraints before route projection.

    Source/target applicability belongs exclusively to the resolved Runtime
    route's ``options`` declaration.
    """

    template = getattr(args, "template", None)
    if template is not None and not is_canonical_template_id(str(template)):
        raise ValueError("--template requires an exact canonical ID from resources list templates")

    inputs = getattr(args, "_docwen_expanded_inputs", getattr(args, "files", ()))
    if getattr(args, "spreadsheet_password_prompt", False) and len(inputs or ()) != 1:
        raise ValueError("--spreadsheet-password-prompt requires exactly one input")

    if getattr(args, "recognize_tables", None) is not None and not getattr(args, "ocr", False):
        raise ValueError("--recognize-tables / --no-recognize-tables requires --ocr")
    ocr_language = getattr(args, "ocr_language", None)
    if ocr_language and not getattr(args, "ocr", False):
        raise ValueError("--ocr-language 需要与 --ocr 同时使用")
    image_mode = getattr(args, "image_mode", None)
    if getattr(args, "no_extract_img", False) and image_mode:
        raise ValueError("--image-mode 不能与 --no-extract-img 同时使用")
    ocr_placement = getattr(args, "ocr_placement", None)
    if ocr_placement and not getattr(args, "ocr", False):
        raise ValueError("--ocr-placement 需要与 --ocr 同时使用")
    if ocr_placement and getattr(args, "no_extract_img", False):
        raise ValueError("--ocr-placement 不能与 --no-extract-img 同时使用")
    if str(image_mode or "").strip().lower() == "base64" and str(ocr_placement or "").strip().lower() == "image_md":
        raise ValueError("--image-mode base64 与 --ocr-placement image_md 不能同时使用；请改用 --ocr-placement main_md")
    checks = getattr(args, "check", None) or []
    if "none" in checks and len(checks) > 1:
        raise ValueError("--check none 不能与其它 --check 同时使用")

    if _is_convert_command(args):
        proofread = bool(getattr(args, "proofread", False))
        if checks and not proofread:
            raise ValueError("convert --check requires --proofread")
        if proofread and str(getattr(args, "to", "")).strip().lower() not in PROOFREAD_DOCUMENT_TARGETS:
            targets = ", ".join(sorted(PROOFREAD_DOCUMENT_TARGETS))
            raise ValueError(f"--proofread requires a Markdown source and one of these document targets: {targets}")


def parse_pages(value: str) -> list[int]:
    """Parse the complete bounded custom expression or reject it unchanged."""
    selection = parse_pdf_split_input(value)
    if selection.mode != "custom":
        raise PageSelectionError("invalid_mode", "A custom page expression is required.")
    return list(selection.pages)


def normalize_proofread_options(checks: list[str]) -> dict[str, Any]:
    if not checks:
        return {}
    if "none" in checks:
        return {
            "enable_symbol_pairing": False,
            "enable_symbol_correction": False,
            "enable_typos_rule": False,
            "enable_sensitive_word": False,
        }
    enabled = set(checks)
    if "all" in enabled:
        enabled.update({"punct", "typo", "symbol", "sensitive"})
    return {
        "enable_symbol_pairing": "punct" in enabled,
        "enable_symbol_correction": "symbol" in enabled,
        "enable_typos_rule": "typo" in enabled,
        "enable_sensitive_word": "sensitive" in enabled,
    }


def normalize_numbering_options(
    clean_mode: str | None,
    add_mode: str | None,
    render_mode: str | None = None,
) -> dict[str, Any]:
    result: dict[str, Any] = {}
    if clean_mode is not None or add_mode is not None:
        normalized_clean = str(clean_mode).strip().lower() if clean_mode is not None else "default"
        normalized_add = str(add_mode).strip().lower() if add_mode is not None else "default"
        if normalized_clean not in {"default", "remove", "keep"}:
            raise ValueError(f"清理序号模式不合法: {normalized_clean}")
        add_numbering = normalized_add not in {"default", "none"}
        result.update(
            remove_numbering=normalized_clean == "remove",
            add_numbering=add_numbering,
            numbering_scheme=normalized_add if add_numbering else "",
        )
    if render_mode is not None:
        normalized_render = str(render_mode).strip().lower()
        if normalized_render not in {"text", "word_native"}:
            raise ValueError(f"标题序号渲染模式不合法: {render_mode}")
        result["heading_numbering_render_mode"] = normalized_render
    return result


def build_execution_options(
    args: argparse.Namespace,
    *,
    route_options: Collection[str] | None = None,
) -> dict[str, Any]:
    """Normalize explicit CLI values without guessing route applicability."""

    options: dict[str, Any] = {}
    if route_options is not None and "locale" in route_options and (locale := getattr(args, "lang", None)):
        options["locale"] = str(locale)

    if template := getattr(args, "template", None):
        options["template_name"] = str(template)
    checks = getattr(args, "check", None) or []
    if not _is_convert_command(args) or getattr(args, "proofread", False):
        options.update(normalize_proofread_options(checks))

    keep_images = True if getattr(args, "extract_img", False) else None
    if getattr(args, "no_extract_img", False):
        keep_images = False
    options.update(
        build_to_markdown_options(
            keep_images=keep_images,
            enable_ocr=True if getattr(args, "ocr", False) else None,
            image_mode=getattr(args, "image_mode", None),
            ocr_placement=getattr(args, "ocr_placement", None),
            ocr_language=getattr(args, "ocr_language", None),
            recognize_tables=getattr(args, "recognize_tables", None),
            image_link_style=getattr(args, "image_link_style", None),
            table_merge_strategy=getattr(args, "table_merge_strategy", None),
        )
    )

    options.update(
        normalize_numbering_options(
            getattr(args, "clean_numbering", None),
            getattr(args, "add_numbering", None),
            getattr(args, "heading_numbering_render_mode", None),
        )
    )
    if heading_mode := getattr(args, "heading_merge_mode", None):
        options["heading_merge_mode"] = str(heading_mode).strip().lower()

    if getattr(args, "spreadsheet_password_prompt", False):
        if route_options is not None and "spreadsheet_password" not in route_options:
            raise ValueError("Canonical runtime route does not declare option: spreadsheet_password")
        password = getpass.getpass("Spreadsheet protection password: ")
        if password:
            options["spreadsheet_password"] = password
    if getattr(args, "allow_spreadsheet_protection_loss", False):
        options["allow_spreadsheet_protection_loss"] = True

    if (pages := getattr(args, "pages", None)) is not None:
        selection = parse_pdf_split_input(pages)
        if selection.mode == "custom":
            options["pages"] = list(selection.pages)
        else:
            options["split_mode"] = selection.mode
    if dpi := getattr(args, "dpi", None):
        options["render_dpi"] = int(dpi)
    if (mode := getattr(args, "mode", None)) is not None:
        if not matches_option_enum(mode, TABLE_MERGE_MODES):
            raise ValueError(f"--mode: {', '.join(TABLE_MERGE_MODES)}")
        options["merge_mode"] = mode
    if getattr(args, "keep_alpha", False):
        options["keep_alpha"] = True
    return options


__all__ = [
    "CHECK_CHOICES",
    "HEADING_MERGE_MODE_CHOICES",
    "HEADING_NUMBERING_RENDER_MODE_CHOICES",
    "IMAGE_LINK_STYLE_CHOICES",
    "IMAGE_MODE_CHOICES",
    "OCR_LANGUAGE_CHOICES",
    "OCR_PLACEMENT_CHOICES",
    "TABLE_MERGE_STRATEGY_CHOICES",
    "build_execution_options",
    "normalize_numbering_options",
    "normalize_proofread_options",
    "parse_pages",
    "validate_execution_options",
]
