"""Explicit CLI language becomes a request fact only on locale-aware routes."""

from __future__ import annotations

import json

import pytest
from tests.support.cli import make_controller_mock_with_cancellation

from docwen_cli import i18n
from docwen_cli.main import main
from docwen_core.models.result import ConversionResult

from ._cli_contract_support import _write_ooxml
from .capability_fixtures import bundled_available_runtime_projection

pytestmark = pytest.mark.integration


@pytest.mark.parametrize("reverse", [False, True])
@pytest.mark.parametrize("jobs", [1, 2])
def test_mixed_batch_projects_language_per_route(tmp_path, capsys, reverse, jobs):
    document, markdown = tmp_path / "A.docx", tmp_path / "B.md"
    _write_ooxml(document)
    markdown.write_text("# Example", encoding="utf-8")
    inputs = [str(document), str(markdown)]
    if reverse:
        inputs.reverse()

    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.describe_runtime_capabilities.return_value = bundled_available_runtime_projection()
    controller.execute_single.return_value = ConversionResult(task_id="checked", success=True)
    previous = i18n.get_cli_locale()
    try:
        code = main(
            ["batch", "validate", *inputs, "--lang", "fr_FR", "--jobs", str(jobs), "--json"],
            controller=controller,
        )
    finally:
        i18n.init_cli_locale(previous)
    output = capsys.readouterr()
    assert code == 0 and json.loads(output.out)["success"]
    assert not output.err
    options = {
        call.args[0].input_refs[0].path: call.args[0].options for call in controller.execute_single.call_args_list
    }
    assert options[str(document)]["locale"] == "fr_FR"
    assert "locale" not in options[str(markdown)]
