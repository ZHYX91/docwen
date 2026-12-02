"""Replace the exact historical system rule that mistook kana for numbers."""

from __future__ import annotations

from copy import deepcopy
from typing import Any

_LEGACY_CIRCLED_PATTERN = r"^[\u2460-\u32BF\u2776-\u277F\u24EB-\u24F4\u24F5-\u24FE\u3220-\u3229]"


def migrate_heading_cleanup_preferences(data: dict[str, Any], shipped: dict[str, Any]) -> dict[str, Any]:
    """Migrate only an unchanged shipped pattern, retaining user choices.

    An edited pattern or an explicitly user-owned rule remains authoritative.
    The corrected pattern comes from the current shipped configuration, so
    execution still consumes only the ordinary request snapshot.
    """
    result = deepcopy(data)
    rules = result.get("rules")
    shipped_rules = shipped.get("rules")
    if not isinstance(rules, list) or not isinstance(shipped_rules, list):
        return result
    replacement = next(
        (
            rule.get("pattern")
            for rule in shipped_rules
            if isinstance(rule, dict) and rule.get("id") == "circled" and rule.get("is_system") is True
        ),
        None,
    )
    if not isinstance(replacement, str) or replacement == _LEGACY_CIRCLED_PATTERN:
        return result
    for rule in rules:
        if (
            isinstance(rule, dict)
            and rule.get("id") == "circled"
            and rule.get("is_system", True) is True
            and rule.get("pattern") == _LEGACY_CIRCLED_PATTERN
        ):
            rule["pattern"] = replacement
    return result
