"""Request-only ownership of Markdown analysis, input admission and template bytes."""

from __future__ import annotations

import hashlib
from dataclasses import replace
from pathlib import Path
from types import SimpleNamespace
from typing import Any
from unittest.mock import Mock

import pytest

from docwen_core.detection import enforce_file_admission
from docwen_core.errors import CancellationRequested
from docwen_core.markdown_analysis import (
    BINDING_SCHEMA,
    Consumption,
    MarkdownAnalysisError,
    build_analysis,
    decode_source,
    resolve_input_extensions,
)
from docwen_core.models import ConversionRequest, FileRef
from docwen_runtime.config import ConfigLoader
from docwen_runtime.markdown_analysis import RuntimeMarkdownAnalysis, prepare_bound_request
from docwen_runtime.numbering import NumberingSchemeRegistry
from docwen_runtime.plugin_registry.registry import PluginRegistry
from docwen_runtime.templates import TemplateRegistry, TemplateStateStore

pytestmark = pytest.mark.contract


def _analyze(source, *, options, config, template_bytes, numbering_registry, locale, **kwargs):
    return build_analysis(
        source,
        extensions=resolve_input_extensions(options["markdown_extensions"], config),
        consumption=Consumption(
            options["template_name"],
            hashlib.sha256(template_bytes).hexdigest(),
            hashlib.sha256(
                str((options.get("locale", locale), numbering_registry.list_schemes())).encode()
            ).hexdigest(),
        ),
        occurrences=(),
    )


@pytest.fixture
def scenario(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    builtin = tmp_path / "builtin"
    builtin.mkdir()
    template = builtin / "template.docx"
    template.write_bytes(
        (Path(__file__).resolve().parents[3] / "templates" / "English General Template.docx").read_bytes()
    )
    state = TemplateStateStore(tmp_path / "state.json", user_dir=tmp_path / "user")
    registry = TemplateRegistry(builtin, state_store=state)
    monkeypatch.setattr(TemplateRegistry, "default", staticmethod(lambda: registry))
    template_id = registry.list_templates("docx")[0].id
    snapshot: dict[str, Any] = {"conversion": {"markdown_extensions": {"input": {"typed_endnotes": True}}}}
    plugin = SimpleNamespace(analyze_markdown=_analyze, convert=lambda ctx: None)
    numbering = NumberingSchemeRegistry(config_snapshot={}, locale_path=tmp_path / "en_US.toml")
    registry_plugins = Mock(spec=PluginRegistry)
    registry_plugins.find_plugin.return_value = plugin
    loader = Mock(spec=ConfigLoader, config_state_trusted=True)
    loader.config.as_dict.return_value = snapshot
    port = RuntimeMarkdownAnalysis(registry_plugins, numbering, loader)
    path = tmp_path / "source"
    path.write_bytes(b"")
    digest = hashlib.sha256(b"").hexdigest()
    segments = [{"id": "s1", "range": {"start": 0, "end": 0}, "sha256": digest}]
    source = decode_source(b"", input_id="document", sha256=digest, source_segments=segments)
    options = {
        "source_segments": segments,
        "template_name": template_id,
        "markdown_extensions": {"input": {"extended_headings": False}},
    }
    analysis = port.analyze(source, options=options)
    ref = FileRef(
        path=str(path),
        format="markdown",
        category="markdown",
        input_kind="document",
        logical_path="source",
        media_type="text/markdown",
        metadata={
            "machine_input_id": "document",
            "machine_input_sha256": digest,
            "machine_input_size_bytes": 0,
            "markdown_analysis_sha256": analysis.sha256,
            "markdown_analysis_options": options,
        },
    )
    request = ConversionRequest(
        "bound",
        [ref],
        "docx",
        config_snapshot=snapshot,
        options={
            **options,
            "heading_merge_mode": "punct_required",
            "markdown_extensions": {"input": analysis.extensions.to_dict()},
            "resource_bindings": {
                "schema": BINDING_SCHEMA,
                "source": source.source.to_dict(),
                "analysis_sha256": analysis.sha256,
                "items": [],
            },
        },
    )

    def prepare():
        return prepare_bound_request(
            request, plugin=plugin, numbering_registry=numbering, cancellation_check=lambda: None
        )

    return SimpleNamespace(
        port=port,
        request=request,
        prepare=prepare,
        template=template,
        options=options,
        state=state,
        source=source,
        analysis=analysis,
    )


def test_bound_analysis_tracks_inherited_output_locale_only_when_used(scenario):
    conversion = scenario.request.config_snapshot["conversion"]
    explicit = {**scenario.options, "locale": "en_US"}
    original = scenario.port.analyze(scenario.source, options=explicit)
    assert "locale" not in scenario.options
    conversion["output_locale"] = "en_US"
    inherited = scenario.port.analyze(scenario.source, options=scenario.options)
    assert inherited.sha256 != scenario.analysis.sha256
    assert scenario.port.analyze(scenario.source, options=explicit).sha256 == original.sha256
    with pytest.raises(MarkdownAnalysisError, match="markdown_analysis_changed"):
        scenario.prepare()


def test_empty_source_and_frozen_template(scenario):
    req = enforce_file_admission(scenario.request)
    assert enforce_file_admission(req) is req
    assert scenario.analysis.extensions.typed_endnotes
    req.config_snapshot["conversion"]["markdown_extensions"]["input"]["extended_headings"] = True
    prepared = scenario.prepare()
    metadata = prepared.input_refs[0].metadata
    assert metadata["markdown_bindings"] == scenario.request.options["resource_bindings"]
    assert "resource_bindings" not in prepared.options
    assert metadata["markdown_template_bytes"] == scenario.template.read_bytes()
    assert metadata["markdown_source"] == scenario.source
    assert metadata["markdown_analysis"] == scenario.analysis
    assert "markdown_template_bytes" not in req.input_refs[0].metadata
    scenario.template.write_bytes(scenario.template.read_bytes() + b"changed")
    with pytest.raises(MarkdownAnalysisError, match="markdown_analysis_changed"):
        scenario.prepare()


def test_disabled_or_noncanonical_template_is_never_substituted(scenario):
    scenario.state.set_enabled(scenario.options["template_name"], False)
    for name in (scenario.options["template_name"], "template", str(scenario.template)):
        with pytest.raises(MarkdownAnalysisError, match=r"^markdown_template_unavailable$"):
            scenario.port.analyze(scenario.source, options={**scenario.options, "template_name": name})


def test_policy_changes_and_unused_handles_rejected_before_attachment_io(scenario):
    request = scenario.request
    request.input_refs.append(
        replace(
            request.input_refs[0],
            path="absent",
            logical_path="img.png",
            input_role="linked_resource",
            input_kind="resource",
            media_type="image/png",
            metadata={"machine_input_id": "img", "machine_input_sha256": "0" * 64, "machine_input_size_bytes": 1},
        )
    )
    with pytest.raises(MarkdownAnalysisError, match="unused_linked_input"):
        scenario.prepare()
    request.config_snapshot["conversion"]["markdown_extensions"]["input"]["typed_endnotes"] = False
    with pytest.raises(MarkdownAnalysisError, match="markdown_extensions_changed"):
        scenario.prepare()


def test_numbering_registry_rebuilt_from_execution_snapshot(scenario):
    scheme = {"level_1": {"format": "Book {1.arabic_half}"}}
    scenario.request.config_snapshot["numbering"] = {"add": {"schemes": {"new": scheme}}}
    with pytest.raises(MarkdownAnalysisError, match="markdown_analysis_changed"):
        scenario.prepare()


def test_changed_bytes_rejected_at_each_admission(scenario):
    req = enforce_file_admission(scenario.request)
    Path(req.input_refs[0].path).write_bytes(b"a")
    with pytest.raises(MarkdownAnalysisError, match="source_size_invalid"):
        enforce_file_admission(req)
    with pytest.raises(MarkdownAnalysisError, match="source_size_invalid"):
        scenario.prepare()


def test_analysis_cancellation_preserved(scenario):
    def cancel():
        raise CancellationRequested("cancelled")

    with pytest.raises(CancellationRequested):
        scenario.port.analyze(scenario.source, options=scenario.options, cancellation_check=cancel)
