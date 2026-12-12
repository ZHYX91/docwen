"""Machine Markdown analysis and bound DOCX preflight, before copying attachments."""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, replace
from hashlib import sha256
from pathlib import Path
from typing import TYPE_CHECKING, Any

from docwen_core.errors import CancellationRequested
from docwen_core.markdown_analysis import (
    MAX_SOURCE_BYTES,
    MarkdownAnalysis,
    MarkdownAnalysisError,
    MarkdownSource,
    decode_source,
    resolve_input_extensions,
    validate_bindings,
)
from docwen_core.models.file_ref import MANAGED_INPUT_SHA256_METADATA_KEY, MANAGED_INPUT_SIZE_BYTES_METADATA_KEY
from docwen_core.models.request import POSTPROCESS_PROOFREAD_OPTION, ConversionRequest
from docwen_runtime._execution_context import _RuntimeReadOnlyConfigView
from docwen_runtime.config import build_heading_cleanup_rules
from docwen_runtime.config.task_language import configured_output_locale
from docwen_runtime.templates import TemplateRegistry

if TYPE_CHECKING:
    from docwen_runtime.config.loader import ConfigLoader
    from docwen_runtime.plugin_registry.registry import PluginRegistry

_SHARED_OPTIONS = frozenset(
    {
        "template_name",
        "markdown_extensions",
        "source_segments",
        "locale",
        "heading_merge_mode",
        "remove_numbering",
        "add_numbering",
        "numbering_scheme",
        "heading_numbering_render_mode",
    }
)


@dataclass(frozen=True)
class RuntimeMarkdownAnalysis:
    plugins: PluginRegistry
    numbering_registry: Any
    config_loader: ConfigLoader | None

    @property
    def available(self) -> bool:
        plugin = self.plugins.find_plugin("markdown", "docx")
        return (
            self.config_loader is not None
            and self.config_loader.config_state_trusted
            and self.numbering_registry is not None
            and callable(getattr(plugin, "analyze_markdown", None))
            and callable(getattr(plugin, "convert", None))
        )

    def analyze(
        self,
        source: MarkdownSource,
        *,
        options: dict[str, Any],
        cancellation_check: Callable[[], None] | None = None,
    ) -> MarkdownAnalysis:
        if not self.available or self.config_loader is None:
            raise MarkdownAnalysisError("markdown_analysis_unavailable")
        analysis, _ = _analyze(
            source,
            options=options,
            plugin=self.plugins.find_plugin("markdown", "docx"),
            snapshot=self.config_loader.config.as_dict(),
            numbering_registry=self.numbering_registry,
            cancellation_check=cancellation_check,
        )
        return analysis


def _analyze(
    source: MarkdownSource,
    *,
    options: dict[str, Any],
    plugin: Any,
    snapshot: dict[str, Any],
    numbering_registry: Any,
    cancellation_check: Callable[[], None] | None,
) -> tuple[MarkdownAnalysis, bytes]:
    if cancellation_check:
        cancellation_check()
    try:
        template_id = options["template_name"]
        template = TemplateRegistry.default().snapshot_docx(template_id)
    except Exception as exc:
        raise MarkdownAnalysisError("markdown_template_unavailable") from exc

    config = _RuntimeReadOnlyConfigView(snapshot)
    extensions = resolve_input_extensions(options.get("markdown_extensions"), config)
    try:
        result = plugin.analyze_markdown(
            source,
            options=options,
            template_bytes=template,
            config=config,
            locale=configured_output_locale(snapshot),
            numbering_registry=numbering_registry.with_config_snapshot(snapshot, locale=options.get("locale")),
            heading_cleanup_rules=build_heading_cleanup_rules(snapshot),
            cancellation_check=cancellation_check,
        )
    except (MarkdownAnalysisError, CancellationRequested):
        raise
    except Exception as exc:
        raise MarkdownAnalysisError("markdown_analysis_failed") from exc
    if cancellation_check:
        cancellation_check()
    if (
        not isinstance(result, MarkdownAnalysis)
        or result.source != source.source
        or result.segments != source.segments
        or result.extensions != extensions
        or result.consumption.template_id != template_id
        or result.consumption.template_sha256 != sha256(template).hexdigest()
    ):
        raise MarkdownAnalysisError("markdown_analysis_inconsistent")
    return result, template


def prepare_bound_request(
    request: ConversionRequest,
    *,
    plugin: Any,
    numbering_registry: Any,
    cancellation_check: Callable[[], None],
) -> ConversionRequest:
    """Recompute against execution configuration. Never accept client-provided private snapshots."""
    sources = [ref for ref in request.input_refs if ref.input_role == "source"]
    resources = [ref for ref in request.input_refs if ref.input_role == "linked_resource"]
    if (
        len(sources) != 1
        or sources[0].format != "markdown"
        or sources[0].input_kind != "document"
        or sources[0].media_type != "text/markdown"
        or request.target_format != "docx"
        or request.action_name
        or len(request.input_refs) != len(resources) + 1
        or len(resources) > 255
        or any(not ref.logical_path for ref in request.input_refs)
        or any(item.input_kind != "resource" for item in resources)
        or any(
            MANAGED_INPUT_SHA256_METADATA_KEY in item.metadata
            or MANAGED_INPUT_SIZE_BYTES_METADATA_KEY in item.metadata
            or not isinstance(item.metadata.get("machine_input_sha256"), str)
            or type(item.metadata.get("machine_input_size_bytes")) is not int
            for item in request.input_refs
        )
    ):
        raise MarkdownAnalysisError("markdown_inputs_invalid")
    ref = sources[0]
    meta = ref.metadata
    options = meta.get("markdown_analysis_options")
    if not isinstance(options, dict) or options.keys() - _SHARED_OPTIONS:
        raise MarkdownAnalysisError("markdown_analysis_missing")
    cancellation_check()
    try:
        size = meta["machine_input_size_bytes"]
        if not 0 <= size <= MAX_SOURCE_BYTES:
            raise MarkdownAnalysisError("source_size_invalid")
        with Path(ref.path).open("rb") as stream:
            data = stream.read(size + 1)
        if len(data) != size:
            raise MarkdownAnalysisError("source_size_invalid")
        source = decode_source(
            data,
            input_id=meta["machine_input_id"],
            sha256=meta["machine_input_sha256"],
            source_segments=options.get("source_segments"),
        )
    except (KeyError, OSError) as exc:
        raise MarkdownAnalysisError("source_identity_invalid") from exc
    analysis, template = _analyze(
        source,
        options=options,
        plugin=plugin,
        snapshot=request.config_snapshot,
        numbering_registry=numbering_registry,
        cancellation_check=cancellation_check,
    )
    effective = {
        "heading_merge_mode": "punct_required",
        **options,
        "markdown_extensions": {"input": analysis.extensions.to_dict()},
    }
    supplied = {
        k: v for k, v in request.options.items() if k not in {"resource_bindings", POSTPROCESS_PROOFREAD_OPTION}
    }
    if supplied.get("markdown_extensions") != effective["markdown_extensions"]:
        raise MarkdownAnalysisError("markdown_extensions_changed")
    if analysis.sha256 != meta.get("markdown_analysis_sha256") or supplied != effective:
        raise MarkdownAnalysisError("markdown_analysis_changed")
    validate_bindings(
        analysis,
        request.options.get("resource_bindings"),
        linked_input_ids=(item.metadata.get("machine_input_id", "") for item in resources),
    )
    # Only this private request copy reaches the converter. WorkspaceManager verifies
    # every typed copy against its declared size and digest before plugin dispatch.
    admitted = replace(
        ref,
        metadata={
            **meta,
            "markdown_analysis": analysis,
            "markdown_bindings": request.options["resource_bindings"],
            "markdown_source": source,
            "markdown_template_bytes": template,
        },
    )
    # Resource bindings are a Machine contract, not a public plugin option.
    return replace(
        request,
        input_refs=[admitted if item is ref else item for item in request.input_refs],
        options={key: value for key, value in request.options.items() if key != "resource_bindings"},
    )
