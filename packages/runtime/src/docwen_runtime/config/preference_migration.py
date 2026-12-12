"""Translate explicit preferences from the public sparse TOML profiles."""

from __future__ import annotations

from copy import deepcopy
from typing import Any

from docwen_core.docx_styles import SHIPPED_STYLE_LOCALES
from docwen_runtime.config.display_migration import migrate_display_preferences
from docwen_runtime.config.heading_numbering_migration import (
    MIGRATION_VERSION_KEY,
    migrate_heading_numbering_preferences,
)
from docwen_runtime.config.validation import ConfigSemanticError

type Preferences = dict[str, dict[str, Any]]


def migrate_preferences(files: Preferences) -> Preferences:
    """Plan moves on copies only. Explicit destination values win, including empty strings."""
    text = files["text.toml"]
    version = text.get(MIGRATION_VERSION_KEY)
    if type(version) is int and version > 1:
        raise ConfigSemanticError("Newer text.toml preferences require a newer DocWen version")

    result = dict(files)
    gui = result["gui.toml"] = migrate_display_preferences(files["gui.toml"])
    result["text.toml"] = migrate_heading_numbering_preferences(text, files["template_fill.toml"])
    conversion = result["conversion.toml"] = deepcopy(files["conversion.toml"])
    language = gui.get("language")
    locale = language.get("locale") if isinstance(language, dict) else None
    if isinstance(locale, str) and locale in SHIPPED_STYLE_LOCALES:
        conversion.setdefault("output_locale", locale)

    formatting = conversion.get("md_to_docx")
    if isinstance(formatting, dict) and "list_separator" in formatting:
        destination = result["template_fill.toml"] = dict(files["template_fill.toml"])
        destination.setdefault("list_separator", formatting.pop("list_separator"))

    for name, default in (("document.toml", "gongwen"), ("layout.toml", "invoice_cn"), ("image.toml", "invoice_cn")):
        options = result[name] = dict(files[name])
        if "to_md_enable_optimization" in options or "to_md_optimization_type" in options:
            enabled = options.pop("to_md_enable_optimization", False)
            resource = options.pop("to_md_optimization_type", default)
            if not isinstance(enabled, bool) or not isinstance(resource, str) or not resource.strip():
                raise ConfigSemanticError(f"Invalid legacy optimization preferences in {name}")
            options.setdefault("to_md_optimization", resource if enabled else "none")

    image = result["image.toml"]
    if "ocr_language" in image:
        ocr = result["ocr.toml"] = dict(files["ocr.toml"])
        ocr.setdefault("language", image.pop("ocr_language"))
    return result
