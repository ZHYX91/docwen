"""Focused tests split from test_numbering_editors_and_batch_dialog.py."""

from __future__ import annotations

from ._numbering_editors_and_batch_dialog_support import (
    pytest,
)

pytestmark = pytest.mark.gui


class TestNumberingSchemeDataContract:
    """Permanent localization and fallback contract for numbering schemes."""

    def test_display_name_translation_and_fallback(self, monkeypatch: pytest.MonkeyPatch) -> None:
        from docwen_gui.widgets.settings import numbering_add_editor

        translations = {"editors.numbering_add.names.localized": "Localized name"}

        def fake_t(key: str) -> str:
            return translations.get(key, f"[{key}]")

        monkeypatch.setattr(numbering_add_editor, "t", fake_t)

        assert (
            numbering_add_editor.NumberingScheme(
                "translated",
                name="Explicit name",
                name_key="localized",
            ).display_name()
            == "Localized name"
        )
        assert (
            numbering_add_editor.NumberingScheme(
                "explicit",
                name="Explicit name",
                name_key="missing",
            ).display_name()
            == "Explicit name"
        )
        assert (
            numbering_add_editor.NumberingScheme(
                "stable-id",
                name_key="missing",
            ).display_name()
            == "stable-id"
        )

    def test_display_description_translation_and_fallback(
        self,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        from docwen_gui.widgets.settings import numbering_add_editor

        translations = {"editors.numbering_add.descriptions.localized": "Localized description"}

        def fake_t(key: str) -> str:
            return translations.get(key, f"[{key}]")

        monkeypatch.setattr(numbering_add_editor, "t", fake_t)

        assert (
            numbering_add_editor.NumberingScheme(
                "translated",
                description="Explicit description",
                description_key="localized",
            ).display_description()
            == "Localized description"
        )
        assert (
            numbering_add_editor.NumberingScheme(
                "explicit",
                description="Explicit description",
                description_key="missing",
            ).display_description()
            == "Explicit description"
        )
        assert (
            numbering_add_editor.NumberingScheme(
                "empty",
                description_key="missing",
            ).display_description()
            == ""
        )
