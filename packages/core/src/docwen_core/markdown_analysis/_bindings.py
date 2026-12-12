"""Check caller mappings against a freshly built analysis without opening an attachment."""

import re
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from typing import Literal
from urllib.parse import parse_qsl, unquote, urlsplit

from ._analysis import MarkdownAnalysis
from ._common import (
    BINDING_SCHEMA,
    MAX_BINDING_BYTES,
    MAX_TARGET_LENGTH,
    MarkdownAnalysisError,
    canonical_json_bytes,
    require,
    valid_id,
)


@dataclass(frozen=True, slots=True)
class ResourceBinding:
    id: str
    input_id: str | None = None
    href: str | None = None
    status: Literal["literal"] | None = None


def _navigation(value: object) -> str:
    code = "navigation_invalid"
    if not isinstance(value, str) or not 1 <= len(value) <= MAX_TARGET_LENGTH:
        raise MarkdownAnalysisError(code)
    try:
        if re.search(r"[\x00-\x20\x7f\\\ud800-\udfff]|%(?![a-fA-F0-9]{2})", value):
            raise MarkdownAnalysisError(code)
        decoded = unquote(value, errors="strict")
        if re.search(r"[\x00-\x1f\x7f\\]", decoded):
            raise MarkdownAnalysisError(code)
        uri = urlsplit(value)
        if uri.scheme == "obsidian":
            require(uri.netloc.lower() == "open" and not uri.path and "#" not in value, code)
            pairs = parse_qsl(uri.query, keep_blank_values=True, strict_parsing=True, errors="strict", max_num_fields=2)
            fields = dict(pairs)
            require(set(fields) == {"vault", "file"}, code)
            vault, file = fields["vault"], fields["file"].partition("#")[0]
            require(bool(vault.strip()) and "/" not in vault and vault not in (".", ".."), code)
            require(not re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", file), code)
            require(all(part.strip() and part not in (".", "..") for part in file.split("/")), code)
        elif uri.scheme in ("https", "http"):
            require(bool(uri.hostname) and uri.username is None and (uri.port is None or uri.port > 0), code)
        elif uri.scheme == "mailto":
            require(not uri.netloc and bool(uri.path) and not uri.path.startswith("/"), code)
        else:
            raise MarkdownAnalysisError(code)
    except ValueError as exc:
        raise MarkdownAnalysisError(code) from exc
    return value


def validate_bindings(
    analysis: MarkdownAnalysis,
    resource_bindings: object,
    *,
    linked_input_ids: Iterable[str],
) -> tuple[ResourceBinding, ...]:
    """Consume only validated linked_resource IDs. Reuse is permitted; unused handles are not."""
    code = "resource_bindings_invalid"
    if not isinstance(resource_bindings, Mapping) or set(resource_bindings) != {
        "schema",
        "source",
        "analysis_sha256",
        "items",
    }:
        raise MarkdownAnalysisError(code)
    require(resource_bindings["schema"] == BINDING_SCHEMA, code)
    source = resource_bindings["source"]
    require(
        isinstance(source, Mapping) and type(source.get("offset_base")) is int and source == analysis.source.to_dict(),
        "binding_source_mismatch",
    )
    require(resource_bindings["analysis_sha256"] == analysis.sha256, "analysis_digest_mismatch")
    items = resource_bindings["items"]
    if not isinstance(items, (list, tuple)) or len(items) != len(analysis.requests):
        raise MarkdownAnalysisError("binding_count_mismatch")

    linked: set[str] = set()
    for key in linked_input_ids:
        require(
            valid_id(key) and key != analysis.source.input_id and key not in linked and len(linked) < 255,
            "linked_input_invalid",
        )
        linked.add(key)

    used: set[str] = set()
    result: list[ResourceBinding] = []
    # Account for canonical compact JSON incrementally, including the separators inside items.
    size = len(
        canonical_json_bytes(
            {
                "schema": BINDING_SCHEMA,
                "source": analysis.source.to_dict(),
                "analysis_sha256": resource_bindings["analysis_sha256"],
                "items": [],
            }
        )
    )
    for request, item in zip(analysis.requests, items, strict=True):
        if not isinstance(item, Mapping) or item.get("id") != request.id:
            raise MarkdownAnalysisError("binding_order_invalid")
        keys = set(item)
        if request.kind == "wiki_navigation" and keys == {"id", "href"}:
            binding = ResourceBinding(request.id, href=_navigation(item["href"]))
        elif request.kind == "wiki_embed" and keys == {"id", "status"} and item["status"] == "literal":
            binding = ResourceBinding(request.id, status="literal")
        elif request.kind in ("image", "wiki_embed") and keys == {"id", "input_id"}:
            key = item["input_id"]
            require(valid_id(key) and key in linked, "linked_input_invalid")
            used.add(key)
            binding = ResourceBinding(request.id, input_id=key)
        else:
            raise MarkdownAnalysisError("binding_kind_invalid")
        size += len(canonical_json_bytes(dict(item))) + int(bool(result))
        require(size <= MAX_BINDING_BYTES, "binding_size_exceeded")
        result.append(binding)
    require(used == linked, "unused_linked_input")
    return tuple(result)
