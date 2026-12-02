"""Build request-owned heading recognizers from numbering schemes."""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any

from docwen_core.text.heading_numbering import (
    DEFAULT_HANDWRITTEN_NUMBER_RULES,
    HeadingCleanupRules,
    compile_clean_rules_from_data,
    compile_scheme_cleanup_rules,
)


def build_heading_cleanup_rules(
    config_snapshot: Mapping[str, Any] | None,
) -> HeadingCleanupRules:
    """Build the complete recognition/deletion scope for one request.

    All enabled schemes participate regardless of UI locale or selected
    generation scheme. Common handwritten formats remain an explicit opt-in.
    """
    snapshot = config_snapshot if isinstance(config_snapshot, Mapping) else {}
    numbering = snapshot.get("numbering", {})
    if not isinstance(numbering, Mapping):
        return ()

    add = numbering.get("add", {})
    add = add if isinstance(add, Mapping) else {}
    schemes = add.get("schemes", {})
    schemes = schemes if isinstance(schemes, Mapping) else {}
    settings = add.get("settings", {})
    settings = settings if isinstance(settings, Mapping) else {}
    order = settings.get("order", ())
    order = order if isinstance(order, (list, tuple)) else ()
    scheme_rules = compile_scheme_cleanup_rules(schemes, order)

    cleanup = numbering.get("cleanup", {})
    cleanup = cleanup if isinstance(cleanup, Mapping) else {}
    cleanup_settings = cleanup.get("settings", {})
    cleanup_settings = cleanup_settings if isinstance(cleanup_settings, Mapping) else {}
    if cleanup_settings.get("include_handwritten", False) is not True:
        return scheme_rules
    return (*scheme_rules, *compile_clean_rules_from_data(DEFAULT_HANDWRITTEN_NUMBER_RULES))


__all__ = ["build_heading_cleanup_rules"]
