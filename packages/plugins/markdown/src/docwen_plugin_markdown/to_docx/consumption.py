"""Request-local choices shared by DOCX rendering and resource analysis."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any

from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_plugin_markdown.template_ownership import validate_template_placeholder_ownership
from docwen_plugin_markdown.template_utils import (
    find_body_placeholder,
    scan_placeholders,
    validate_body_placeholder_placement,
)
from docwen_plugin_markdown.to_docx.bibliography import without_reserved_bibliography_placeholder
from docwen_plugin_markdown.yaml_processor import ensure_title_fallback

_MISSING = object()


def config_value(config: object, key: str, default: object = None) -> object:
    try:
        return config.get(key, default)  # type: ignore[attr-defined]
    except Exception:
        return default


def request_link_config(config: object) -> LinkRuntimeConfig:
    """Project this conversion request's immutable Link settings."""
    raw = config_value(config, "link", {})
    if not isinstance(raw, Mapping):
        return LinkRuntimeConfig()
    return LinkRuntimeConfig.from_config(dict(raw))


def option_or_config(
    options: Mapping[str, object],
    option_key: str,
    config: object,
    config_key: str,
    default: str,
    *,
    allowed: set[str] | None = None,
) -> str:
    raw = options.get(option_key, _MISSING)
    if raw is _MISSING or raw is None or str(raw).strip() == "":
        raw = config_value(config, config_key, default)
    value = str(raw or default).strip().lower()
    if allowed is not None and value not in allowed:
        return default
    return value


@dataclass(frozen=True, slots=True)
class HeadingPolicy:
    remove: bool
    add: bool
    mode: str
    scheme: str


def heading_policy(options: Mapping[str, object], config: object) -> HeadingPolicy:
    return HeadingPolicy(
        bool(
            options["remove_numbering"]
            if "remove_numbering" in options
            else config_value(config, "text.remove_numbering", False)
        ),
        bool(
            options["add_numbering"]
            if "add_numbering" in options
            else config_value(config, "text.add_numbering", False)
        ),
        option_or_config(
            options,
            "heading_numbering_render_mode",
            config,
            "text.heading_numbering_render_mode",
            "text",
            allowed={"text", "word_native"},
        ),
        str(options.get("numbering_scheme", config_value(config, "text.numbering_scheme", "hierarchical_standard"))),
    )


def merge_mode(options: Mapping[str, object], config: object) -> str:
    return option_or_config(
        options,
        "heading_merge_mode",
        config,
        "conversion.md_to_docx.heading_merge_mode",
        "punct_required",
        allowed={"punct_required", "always", "never"},
    )


def template_has_body(doc: Any) -> bool:
    validate_template_placeholder_ownership(doc)
    validate_body_placeholder_placement(doc)
    return find_body_placeholder(doc) is not None


def template_fields(doc: Any) -> dict[str, list[Any]]:
    return without_reserved_bibliography_placeholder(scan_placeholders(doc))


def fill_title(values: dict[str, Any], fields: Mapping[str, object], stem: str) -> dict[str, Any]:
    result = dict(values)
    ensure_title_fallback(result, placeholder_names=fields, source_stem=stem)
    return result
