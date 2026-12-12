"""Fail-closed resolution inside a request-declared virtual input root."""

from __future__ import annotations

import hashlib
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from itertools import chain
from pathlib import Path, PurePosixPath
from urllib.parse import unquote, urlsplit

from docwen_core.links._data_uri import InlineImageBudget, resolve_data_uri_image_to_temp_file
from docwen_core.links._markdown_inline import parse_inline_link
from docwen_core.links._markdown_references import parse_markdown_image
from docwen_core.links._non_embed import _map_visible_markdown, _visible_markdown_images
from docwen_core.links._wiki import match_wiki_embed, match_wiki_link

MARKDOWN_RESOURCE_BINDINGS_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "required": ["authored_sha256", "images"],
    "properties": {
        "authored_sha256": {"type": "string", "pattern": "^[0-9a-f]{64}$"},
        "images": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["authored_token", "logical_path"],
                "properties": {
                    "authored_token": {"type": "string", "minLength": 1},
                    "logical_path": {"type": "string", "minLength": 1},
                },
            },
        },
        "wiki_links": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["authored_token", "href"],
                "properties": {
                    "authored_token": {"type": "string", "minLength": 1},
                    "href": {"type": "string", "minLength": 1},
                },
            },
        },
    },
}

_REMOTE_LINK_SCHEMES = frozenset({"ftp", "http", "https", "mailto"})
_DECLARED_WIKI_SCHEMES = frozenset({"http", "https", "mailto", "obsidian"})


class DeclaredResourceError(ValueError):
    """Raised when a local resource is not a declared request input."""


@dataclass(frozen=True, slots=True)
class DeclaredResourceResolver:
    """Resolve Markdown targets through declared inputs and request staging."""

    source_logical_path: str
    resources: dict[str, str]
    bindings: dict[str, str] = field(default_factory=dict)
    wiki_links: dict[str, str] = field(default_factory=dict)
    staging_dir: Path | None = None
    inline_budget: InlineImageBudget | None = None
    _inline_paths: dict[bytes, str] = field(default_factory=dict, init=False, repr=False, compare=False)

    def with_bindings(
        self, source: str, value: object, *, structural_tables: bool = False, extended_headings: bool = False
    ) -> DeclaredResourceResolver:
        """Authenticate token bindings against this source and the declared inventory."""
        if value is None:
            return self
        if not isinstance(value, dict):
            raise DeclaredResourceError("invalid Markdown resource bindings")
        allowed_keys = {"authored_sha256", "images", "wiki_links"}
        if set(value) - allowed_keys or not {"authored_sha256", "images"} <= set(value):
            raise DeclaredResourceError("invalid Markdown resource bindings")
        if value["authored_sha256"] != hashlib.sha256(source.encode("utf-8")).hexdigest():
            raise DeclaredResourceError("Markdown resource bindings source hash mismatch")
        images = value["images"]
        if not isinstance(images, list):
            raise DeclaredResourceError("invalid Markdown image bindings")
        raw_wiki_links = value.get("wiki_links", [])
        if not isinstance(raw_wiki_links, list):
            raise DeclaredResourceError("invalid Markdown wiki link bindings")
        image_token_lengths = {
            len(token)
            for item in images
            if isinstance(item, dict) and isinstance(token := item.get("authored_token"), str)
        }
        visible_tokens: set[str] = set()
        visible_wiki_links: set[str] = set()

        def collect(segment: str) -> str:
            if images:
                visible_tokens.update(
                    segment[start : image.end]
                    for start, image in _visible_markdown_images(segment)
                    if image.end - start in image_token_lengths
                )
            index = 0
            while index < len(segment):
                construct = parse_markdown_image(segment, index)
                if construct is not None:
                    index = construct.end
                    continue
                link = parse_inline_link(segment, index, image=False)
                if link is not None:
                    index = link.end
                    continue
                wiki = match_wiki_embed(segment, index)
                if wiki is not None:
                    visible_tokens.add(wiki.group(0))
                    index = wiki.end()
                    continue
                navigation = match_wiki_link(segment, index)
                if navigation is not None:
                    visible_wiki_links.add(navigation.group(0))
                    index = navigation.end()
                    continue
                index += 1
            return segment

        if images or raw_wiki_links:
            _map_visible_markdown(
                source.removeprefix("\ufeff"),
                collect,
                protect_source_comments=True,
                structural_tables=structural_tables,
                extended_headings=extended_headings,
            )
        bindings: dict[str, str] = {}
        for item in images:
            if not isinstance(item, dict) or set(item) != {"authored_token", "logical_path"}:
                raise DeclaredResourceError("invalid Markdown image binding")
            token, logical = item["authored_token"], item["logical_path"]
            if not isinstance(token, str) or token not in visible_tokens:
                raise DeclaredResourceError("image binding is not a visible authored image")
            if not isinstance(logical, str) or logical not in self.resources:
                raise DeclaredResourceError("image binding targets an undeclared resource")
            if token in bindings and bindings[token] != logical:
                raise DeclaredResourceError("conflicting image bindings")
            bindings[token] = logical
        wiki_links: dict[str, str] = {}
        for item in raw_wiki_links:
            if not isinstance(item, dict) or set(item) != {"authored_token", "href"}:
                raise DeclaredResourceError("invalid Markdown wiki link binding")
            token, href = item["authored_token"], item["href"]
            if not isinstance(token, str) or token not in visible_wiki_links:
                raise DeclaredResourceError("wiki link binding is not a visible authored wiki link")
            if not isinstance(href, str):
                raise DeclaredResourceError("invalid Markdown wiki link href")
            parsed_href = urlsplit(href)
            if parsed_href.scheme.lower() not in _DECLARED_WIKI_SCHEMES:
                raise DeclaredResourceError("unsupported declared wiki link target")
            if token in wiki_links and wiki_links[token] != href:
                raise DeclaredResourceError("conflicting wiki link bindings")
            wiki_links[token] = href
        return replace(self, bindings=bindings, wiki_links=wiki_links)

    def resolve_image(self, authored_token: str, target: str) -> str:
        logical = self.bindings.get(authored_token)
        if logical is not None:
            return self.resources[logical]
        if target[:5].lower() == "data:":
            embed = match_wiki_embed(authored_token, 0)
            if embed is None or embed.end() != len(authored_token):
                return self._resolve_inline_image(target)
        return self.resolve(target)

    def _resolve_inline_image(self, target: str) -> str:
        if self.staging_dir is None:
            raise DeclaredResourceError("inline image requires a request staging directory")
        identity = hashlib.sha256(target.encode("utf-8")).digest()
        if identity in self._inline_paths:
            return self._inline_paths[identity]
        path = resolve_data_uri_image_to_temp_file(
            target, temp_dir=str(self.staging_dir), docx_raster=True, inline_budget=self.inline_budget
        )
        if path is None:
            raise DeclaredResourceError("inline image is not a supported base64 raster within the size limit")
        self._inline_paths[identity] = path
        return path

    def logical_image_name(self, path: str) -> str:
        """Return a declared basename, never the name of a private staged copy."""
        names = {PurePosixPath(key).name for key, physical in self.resources.items() if physical == path}
        return names.pop() if len(names) == 1 else ""

    def owns_inline_image(self, path: str) -> bool:
        """Identify an inline raster already validated for this request."""
        return path in self._inline_paths.values()

    def resolve_wiki_link(self, authored_token: str, target: str) -> str | None:
        """Return the authenticated navigation URI for one authored WikiLink."""

        del target
        return self.wiki_links.get(authored_token)

    def resolve(self, target: str) -> str:
        decoded_target = unquote(target)
        normalized_physical = decoded_target.replace("/", "\\")
        for physical in chain(self.resources.values(), self._inline_paths.values()):
            if normalized_physical == physical.replace("/", "\\"):
                return physical
        parsed = urlsplit(target)
        if parsed.scheme or parsed.netloc or target.startswith(("/", "\\")) or "\\" in target:
            raise DeclaredResourceError("resource target must be a relative POSIX path")
        raw = unquote(parsed.path)
        base = PurePosixPath(self.source_logical_path).parent
        candidate = base.joinpath(PurePosixPath(raw))
        if any(part in {"", ".", ".."} for part in candidate.parts):
            raise DeclaredResourceError("resource target is not normalized")
        logical_path = candidate.as_posix()
        resolved = self.resources.get(logical_path)
        if resolved is None:
            raise DeclaredResourceError(f"undeclared linked resource: {logical_path}")
        return resolved


def bind_declared_markdown_images(text: str, resolver: DeclaredResourceResolver) -> str:
    """Replace standard Markdown image destinations with declared physical copies."""
    from docwen_core.links._markdown_inline import parse_markdown_destination

    def bind(segment: str) -> str:
        parts: list[str] = []
        cursor = 0
        for index, construct in _visible_markdown_images(segment):
            parsed = parse_markdown_destination(construct.target, allow_image_size=True)
            if parsed is None:
                raise DeclaredResourceError("invalid Markdown image destination")
            physical_path = resolver.resolve_image(segment[index : construct.end], parsed.destination)
            escaped = physical_path.replace("\\", "/")
            label = construct.display_label if construct.display_label is not None else construct.label
            replacement = f"![{label}](<{escaped}>{parsed.suffix})"
            parts.extend((segment[cursor:index], replacement))
            cursor = construct.end
        parts.append(segment[cursor:])
        return "".join(parts)

    return _map_visible_markdown(text, bind, protect_source_comments=True)


def reject_declared_input_link_lookups(
    text: str,
    *,
    wiki_mode: str = "resolve",
    declared_wiki_link: Callable[[str, str], str | None] | None = None,
) -> None:
    """Reject link forms that would make a declared-input task probe local files."""

    if wiki_mode in {"keep", "extract_text", "extract_address", "remove"}:
        return

    def reject(segment: str) -> str:
        index = 0
        while index < len(segment):
            construct = parse_inline_link(segment, index, image=True)
            if construct is None:
                construct = parse_inline_link(segment, index, image=False)
            if construct is not None:
                index = construct.end
                continue
            embed = match_wiki_embed(segment, index)
            if embed is not None:
                index = embed.end()
                continue
            match = match_wiki_link(segment, index)
            if match is None:
                index += 1
                continue
            index = match.end()
            authored_token = match.group(0)
            target = match.group(1)
            if target.startswith("#") or urlsplit(target).scheme.lower() in _REMOTE_LINK_SCHEMES:
                continue
            if declared_wiki_link is not None and declared_wiki_link(authored_token, target) is not None:
                continue
            raise DeclaredResourceError("local wiki link resolution is unavailable for declared-input requests")
        return segment

    _map_visible_markdown(text, reject, include_front_matter=False)
