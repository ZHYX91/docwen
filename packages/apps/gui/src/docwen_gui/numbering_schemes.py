"""Shared accessors for numbering schemes used by GUI surfaces."""

from __future__ import annotations

from collections.abc import Mapping
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from PySide6.QtWidgets import QComboBox


def _scheme_name(scheme_id: str, raw: Mapping) -> str:
    from docwen_gui.i18n import t

    name = str(raw.get("name") or "")
    name_key = str(raw.get("name_key") or "")
    if not name and name_key:
        name = t(f"editors.numbering_add.names.{name_key}", name_key)
    return name or scheme_id


def numbering_scheme_exists(config_data: object, scheme_id: object) -> bool:
    """Explicit saved IDs remain valid even outside the current locale picker."""
    if not isinstance(config_data, Mapping) or not isinstance(scheme_id, str) or not scheme_id:
        return False
    schemes = config_data.get("schemes", {})
    return isinstance(schemes, Mapping) and isinstance(schemes.get(scheme_id.strip()), Mapping)


def numbering_scheme_unavailable_hint(scheme_id: str) -> str:
    from docwen_gui.i18n import isolate_filename, t

    return t("action_area.numbering_scheme_unavailable_hint", scheme=isolate_filename(scheme_id))


def select_numbering_scheme(combo: QComboBox, scheme_id: str, *, config_data: object) -> None:
    """Project a selected ID without silently displaying the first other scheme."""
    from PySide6.QtCore import QSignalBlocker

    from docwen_gui.i18n import t

    with QSignalBlocker(combo):
        # The runtime already trims explicit IDs. Match that lookup while
        # retaining the original saved value until the user makes a choice.
        key = scheme_id.strip()
        index = combo.findData(key)
        exists = numbering_scheme_exists(config_data, scheme_id)
        if not exists and index >= 0:
            combo.removeItem(index)
            index = -1
        if index < 0 and exists:
            # Locale filters offered choices, not explicit saved IDs. Retain the
            # selected existing scheme with its real name, as the runtime does.
            assert isinstance(config_data, Mapping)
            combo.addItem(_scheme_name(key, config_data["schemes"][key]), key)
            index = combo.count() - 1
        unavailable = index < 0
        combo.setPlaceholderText(t("action_area.numbering_scheme_unavailable") if unavailable else "")
        combo.setCurrentIndex(index)
        hint = numbering_scheme_unavailable_hint(scheme_id) if unavailable else t("settings.text.scheme_tooltip")
        combo.setToolTip(hint)
        combo.setAccessibleDescription(hint if unavailable else "")


def get_numbering_scheme_items(
    locale: str | None = None,
    *,
    config_data: object,
) -> list[tuple[str, str]]:
    """Project ``(display_name, scheme_id)`` from an injected config value."""
    if not isinstance(config_data, Mapping):
        return []

    from docwen_gui.i18n import get_locale
    from docwen_runtime.i18n import locale_is_eligible

    active_locale = str(locale or get_locale())

    raw_settings = config_data.get("settings", {})
    raw_schemes = config_data.get("schemes", {})
    settings = raw_settings if isinstance(raw_settings, Mapping) else {}
    schemes = raw_schemes if isinstance(raw_schemes, Mapping) else {}
    raw_order = settings.get("order", [])
    order = [str(item) for item in raw_order] if isinstance(raw_order, (list, tuple)) else []
    scheme_ids = [*order, *(str(key) for key in schemes if str(key) not in order)]
    items: list[tuple[str, str]] = []
    for scheme_id in scheme_ids:
        raw = schemes.get(scheme_id)
        if not isinstance(raw, Mapping):
            continue
        if not locale_is_eligible(raw.get("locales", ["*"]), active_locale):
            continue
        items.append((_scheme_name(scheme_id, raw), scheme_id))
    return items
