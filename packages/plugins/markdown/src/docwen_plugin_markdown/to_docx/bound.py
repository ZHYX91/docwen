"""Occurrence-bound projection into the existing Markdown writer. No path fallback."""

from __future__ import annotations

import re
import secrets
import tempfile
import warnings
from bisect import bisect_right
from collections.abc import Callable
from hashlib import sha256
from pathlib import Path, PurePosixPath
from typing import TYPE_CHECKING
from urllib.parse import unquote

from PIL import Image

from docwen_core.embedded_image import EmbeddedImageError, load_embedded_frames
from docwen_core.export_semantics import LinkRuntimeConfig
from docwen_core.links import (
    DeclaredResourceResolver,
    InlineImageBudget,
    escape_markdown_source_literal,
    normalize_docx_jpeg,
)
from docwen_core.links.resource_occurrences import reference_label_source
from docwen_core.markdown_analysis import (
    MarkdownAnalysis,
    MarkdownAnalysisError,
    MarkdownSource,
    ResourceBinding,
    ResourceRequest,
    SourceSegment,
    validate_bindings,
)
from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.models.file_ref import FileRef
from docwen_core.models.result import DiagnosticRange
from docwen_core.models.semantic_document import SemanticMarkdownSource
from docwen_core.text.heading_numbering import HeadingCleanupRules
from docwen_core.yaml_tools import read_front_matter

if TYPE_CHECKING:
    from docwen_plugin_markdown.runtime_semantics_v3 import RuntimeSemanticsV3Plan

_FORMATS = {"image/png": "PNG", "image/jpeg": "JPEG", "image/bmp": "BMP", "image/gif": "GIF", "image/webp": "WEBP"}


def _raster(ref: FileRef, staging: Path, check: Callable[[], None]) -> tuple[str, bool]:
    """Validate the actual staged raster against its declared type before rendering."""
    fmt = _FORMATS.get(ref.media_type)
    if not fmt:
        raise MarkdownAnalysisError("linked_image_type_invalid")
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("error", Image.DecompressionBombWarning)
            with Path(ref.path).open("rb") as stream:
                header = stream.read(10)
                stream.seek(0)
                with Image.open(stream, formats=[fmt]) as image:
                    if image.format != fmt:
                        raise MarkdownAnalysisError("linked_image_type_invalid")
                    image.verify()
            with Image.open(ref.path, formats=[fmt]) as image:
                load_embedded_frames(image, check=check)
                if fmt == "JPEG":
                    normalized = normalize_docx_jpeg(image, header)
                    if normalized is not None:
                        with tempfile.NamedTemporaryFile(suffix=".jpg", dir=staging, delete=False) as out:
                            out.write(normalized)
                            return out.name, False
                if fmt == "WEBP":
                    image.seek(0)
                    with tempfile.NamedTemporaryFile(suffix=".png", dir=staging, delete=False) as out:
                        image.save(out, format="PNG")
                        return out.name, bool(getattr(image, "is_animated", False))
    except EmbeddedImageError as exc:
        raise MarkdownAnalysisError("linked_image_size_invalid") from exc
    except (Image.DecompressionBombError, Image.DecompressionBombWarning, OSError, SyntaxError) as exc:
        raise MarkdownAnalysisError("linked_image_invalid") from exc
    return ref.path, False


class BoundMarkdown:
    """Translate authorized spans to private handles; each may be consumed only once."""

    fail_closed = True

    def __init__(
        self,
        source_ref: FileRef,
        inputs: tuple[FileRef, ...],
        bindings: object,
        staging: Path,
        check: Callable[[], None],
    ):
        meta = source_ref.metadata
        self.source: MarkdownSource = meta["markdown_source"]
        self.analysis: MarkdownAnalysis = meta["markdown_analysis"]
        self.template_bytes: bytes = meta["markdown_template_bytes"]
        if (
            sha256(self.template_bytes).hexdigest() != self.analysis.consumption.template_sha256
            or self.analysis.source != self.source.source
            or self.source.segments != self.analysis.segments
            or self.analysis.sha256 != meta["markdown_analysis_sha256"]
        ):
            raise MarkdownAnalysisError("analysis_digest_mismatch")
        refs = {ref.metadata["machine_input_id"]: ref for ref in inputs if ref.input_role == "linked_resource"}
        validated = validate_bindings(self.analysis, bindings, linked_input_ids=refs)
        self.selections: dict[str, list[tuple[ResourceRequest, ResourceBinding]]] = {}
        for request, binding in zip(self.analysis.requests, validated, strict=True):
            self.selections.setdefault(request.segment_id, []).append((request, binding))
        self.refs = refs
        self.check = check
        self.staging = staging
        self.paths: dict[str, str] = {}
        self.image_names: dict[str, str] = {}
        self.animated_inputs: set[str] = set()
        self.omitted: list[tuple[str, DiagnosticRange]] = []
        self.inline = DeclaredResourceResolver(
            source_logical_path=source_ref.logical_path,
            resources={},
            staging_dir=staging,
            inline_budget=InlineImageBudget(),
        )
        self.prefix = "DW" + secrets.token_hex(20) + "R"
        self.authored_fields: dict[str, object] = {}
        self.fields: dict[str, tuple[str, str]] = {}
        self.images: dict[str, str] = {}
        self.links: dict[str, str] = {}
        self.originals: dict[str, str] = {}
        self.origins: dict[str, SemanticMarkdownSource] = {}
        self.pattern = re.compile(re.escape(self.prefix) + r"[0-9]+Z")
        self.authorized: dict[str, str] = {}

    def project(
        self,
        segment: SourceSegment,
        plan: RuntimeSemanticsV3Plan | None,
        links: LinkRuntimeConfig,
        *,
        cleanup_rules: HeadingCleanupRules | None,
        projection: MarkdownProjection | None = None,
    ) -> str:
        from docwen_plugin_markdown.to_docx.analysis import segment_edits
        from docwen_plugin_markdown.to_docx.segments import shielded_range

        source = self.source.text[segment.range.start : segment.range.end]
        text = plan.shielded_source if plan else source
        front = read_front_matter(source)
        front_end = front.end if front else 0
        if front and segment == self.source.segments[0]:
            self.authored_fields = front.properties()

        edits = iter(
            segment_edits(
                plan, self.analysis.extensions, links, self.check, segment_id=segment.id, cleanup_rules=cleanup_rules
            )
            if plan
            else ()
        )
        edit = next(edits, None)
        pieces = []
        cursor = 0

        def emit_until(stop: int) -> None:
            nonlocal cursor, edit
            while edit is not None and edit.start < stop:
                if edit.start < cursor or edit.end > stop:
                    raise MarkdownAnalysisError("bound_source_changed")
                if projection:
                    projection.edit(edit.start, edit.end, edit.replacement)
                pieces.extend((text[cursor : edit.start], edit.replacement))
                if edit.warning:
                    # The warning belongs to the original snapshot, not the shielded projection.
                    assert plan is not None
                    i = bisect_right(plan.edits, edit.start, key=lambda item: item[1] + item[2])
                    delta = plan.edits[i - 1][2] if i else 0
                    if source[edit.start - delta : edit.end - delta] != text[edit.start : edit.end]:
                        raise MarkdownAnalysisError("bound_source_changed")
                    self.omitted.append(
                        (
                            edit.warning,
                            DiagnosticRange(
                                segment.range.start + edit.start - delta, segment.range.start + edit.end - delta
                            ),
                        )
                    )
                cursor = edit.end
                edit = next(edits, None)
            pieces.append(text[cursor:stop])

        for item, binding in self.selections.get(segment.id, ()):
            local = DiagnosticRange(item.range.start - segment.range.start, item.range.end - segment.range.start)
            span = shielded_range(plan, local) if plan else local
            token = source[local.start : local.end]
            if text[span.start : span.end] != token:
                raise MarkdownAnalysisError("bound_source_changed")
            emit_until(span.start)
            handle = self.prefix + item.id[1:] + "Z"
            if binding.status == "literal":
                self.omitted.append(("literal", item.range))
                replacement = escape_markdown_source_literal(token)
            elif binding.href:
                alias = token[2:-2].partition("|")[2].strip() or item.target
                if local.start < front_end:
                    self.fields[handle] = (alias, binding.href)
                    replacement = handle
                else:
                    self.links[handle] = binding.href
                    replacement = f"[[{handle}\\|{alias}]]"
            else:
                assert binding.input_id is not None
                # The Wiki renderer derives absent alt text from the last component.
                # Preserve it without letting an authored path resolve a file.
                key = handle + "/" + item.target if item.syntax == "wiki" else handle + ".png"
                if item.definition_range:
                    # Only the display label survives conversion to an inline image.
                    # Apply its note indents and consume those of the discarded
                    # lookup label. Other overlapping edits remain invalid.
                    start = span.start + 2
                    end = start + len(reference_label_source(token))
                    label: list[str] = []
                    while edit and edit.note_indent and span.start <= edit.start and edit.end <= span.end:
                        if edit.start < end:
                            if edit.start < start or edit.end > end:
                                raise MarkdownAnalysisError("bound_source_changed")
                            label.extend((text[start : edit.start], edit.replacement))
                            start = edit.end
                        edit = next(edits, None)
                    label.append(text[start:end])
                    replacement = f"![{''.join(label)}](<{key}>)"
                else:
                    replacement = (
                        token[: item.target_range.start - item.range.start]
                        + key
                        + token[item.target_range.end - item.range.start :]
                    )
                self.images[key] = binding.input_id
                self.originals[replacement] = token
                definition = item.definition_range
                self.origins[replacement] = SemanticMarkdownSource(
                    self.source.source.input_id,
                    self.source.source.sha256,
                    item.range.start,
                    item.range.end,
                    definition.start if definition else None,
                    definition.end if definition else None,
                )
            pieces.append(replacement)
            if projection:
                if binding.href and local.start >= front_end:
                    # A copied alias is still authored text, even though the URL
                    # is now a private handle. Do not assign the whole link to it.
                    alias_text = token[2:-2].partition("|")[2]
                    alias_start = (
                        span.end - 2 - len(alias_text.lstrip())
                        if alias_text.strip()
                        else span.start + item.target_range.start - item.range.start
                    )
                    projection.project_link(span.start, span.end, replacement, alias_start, alias)
                else:
                    projection.edit(span.start, span.end, replacement)
            cursor = span.end
        emit_until(len(text))
        result = "".join(pieces)
        return projection.finish(result) if projection else result

    def field_links(self, value: str, issue: Callable[[str, str], str]) -> str:
        def emit(match: re.Match[str]) -> str:
            return issue(*self.fields.pop(match.group()))

        return self.pattern.sub(emit, value)

    def resolve_wiki_link(self, authored_token: str, target: str) -> str | None:
        if target.startswith("#"):
            return None
        if target not in self.links:
            raise MarkdownAnalysisError("unplanned_wiki_link")
        return self.links.pop(target)

    def resolve_image(self, authored_token: str, target: str) -> str:
        if target.startswith("data:"):
            path = self.inline.resolve_image(authored_token, target)
        else:
            if target not in self.images:
                raise MarkdownAnalysisError("unplanned_image")
            input_id = self.images.pop(target)
            if input_id not in self.paths:
                self.paths[input_id], reduced = _raster(self.refs[input_id], self.staging, self.check)
                if reduced:
                    self.animated_inputs.add(input_id)
            path = self.paths[input_id]
            ref = self.refs[input_id]
            name = PurePosixPath(ref.logical_path)
            if name.name:
                self.image_names[path] = name.with_suffix(".png").name if ref.media_type == "image/webp" else name.name
        self.authorized[path.replace("\\", "/")] = path
        return path

    def resolve(self, target: str) -> str:
        path = unquote(target).replace("\\", "/")
        if path not in self.authorized:
            raise MarkdownAnalysisError("unplanned_image")
        return self.authorized[path]

    def logical_image_name(self, path: str) -> str:
        return self.image_names.get(path, "")

    def owns_inline_image(self, path: str) -> bool:
        return self.inline.owns_inline_image(path)

    def verify(self) -> None:
        if self.images or self.links or self.fields:
            raise MarkdownAnalysisError("binding_not_consumed")
