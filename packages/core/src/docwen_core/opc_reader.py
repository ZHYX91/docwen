"""Request-owned read-only OPC view for exact-name third-party loaders.

Only relationships exposed to a loader are projected in memory. Original ZIP
members, content, and product-owned authentication records remain untouched.
"""

from __future__ import annotations

import posixpath
from collections.abc import Callable
from functools import cached_property
from pathlib import Path
from types import TracebackType
from typing import BinaryIO
from zipfile import ZipFile, ZipInfo

from lxml import etree

from docwen_core.docx_package_parts import DocxPartError, relationship_part_name, resolve_part_target
from docwen_core.opc_identity import MAX_PACKAGE_XML_BYTES, opc_part_key

_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"


class OpcContentTypes:
    """ASCII-only content-type selection; explicit overrides precede defaults."""

    def __init__(self, payload: bytes) -> None:
        root = etree.fromstring(payload, etree.XMLParser(resolve_entities=False, no_network=True))
        if root.tag != f"{{{_TYPES}}}Types":
            raise ValueError("Invalid OPC content types root")
        self._overrides: dict[str, str | None] = {}
        self._defaults: dict[str, str | None] = {}
        for item in root:
            if item.tag == f"{{{_TYPES}}}Override":
                target, key = self._overrides, opc_part_key(item.get("PartName", ""))
            elif item.tag == f"{{{_TYPES}}}Default":
                target, key = self._defaults, opc_part_key(item.get("Extension", ""))
            else:
                continue
            target[key] = None if key in target else str(item.get("ContentType", ""))

    def __getitem__(self, part_name: str) -> str:
        key = opc_part_key(str(part_name))
        if key in self._overrides:
            value = self._overrides[key]
            if value is None:
                raise ValueError("Part has duplicate content-type overrides")
            return value
        extension = key.rsplit(".", 1)[-1]
        if extension in self._defaults:
            value = self._defaults[extension]
            if value is None:
                raise ValueError("Part has ambiguous default content types")
            return value
        raise KeyError(f"no content type for partname {part_name!r}")


class OpcPackageView:
    """One owned ZIP handle with unique actual names and bounded metadata reads."""

    def __init__(self, source: str | Path | BinaryIO, *, cancel_check: Callable[[], None] | None = None) -> None:
        self._cancel_check = cancel_check
        self._check_cancel()
        self._package = ZipFile(source, "r")
        self._parts: dict[str, ZipInfo] = {}
        try:
            for info in self._package.infolist():
                self._check_cancel()
                if info.is_dir():
                    continue
                name = info.orig_filename
                if (
                    name != info.filename
                    or "\\" in name
                    or name.startswith("/")
                    or any(segment in {"", ".", ".."} for segment in name.split("/"))
                ):
                    raise ValueError("OPC package contains an ambiguous part name")
                key = opc_part_key(name)
                if key in self._parts:
                    if self._parts[key].filename == name:
                        raise ValueError(f"OPC package contains duplicate ZIP members: {name}")
                    raise ValueError(f"duplicate OPC part: {name}")
                self._parts[key] = info
        except BaseException:
            self.close()
            raise

    def __enter__(self) -> OpcPackageView:
        return self

    def __exit__(
        self, exc_type: type[BaseException] | None, exc: BaseException | None, traceback: TracebackType | None
    ) -> None:
        self.close()

    def close(self) -> None:
        self._package.close()

    def _check_cancel(self) -> None:
        if self._cancel_check is not None:
            self._cancel_check()

    def canonical_name(self, name: str) -> str:
        """Return the real ZIP spelling for a unique ASCII-equivalent name."""
        return self._parts[opc_part_key(name.lstrip("/"))].filename

    def __contains__(self, name: object) -> bool:
        if not isinstance(name, str):
            return False
        requested = name.lstrip("/")
        info = self._parts.get(opc_part_key(requested))
        return info is not None and info.filename == requested

    def __getitem__(self, name: str) -> bytes:
        # Graph loaders must consume only actual names produced by the internal
        # relationship projection. Alias lookup here would also "repair" unknown
        # TargetMode/invalid URI references skipped by that projection and could
        # construct multiple objects for one physical part.
        if name not in self:
            raise KeyError(name)
        return self._read(name)

    def _read(self, name: str, *, metadata: bool = False) -> bytes:
        self._check_cancel()
        info = self._parts[opc_part_key(str(name).lstrip("/"))]
        if metadata and info.file_size > MAX_PACKAGE_XML_BYTES:
            raise ValueError("OPC package XML exceeds the read limit")
        with self._package.open(info) as stream:
            payload = stream.read(MAX_PACKAGE_XML_BYTES + 1) if metadata else stream.read()
        self._check_cancel()
        if metadata and len(payload) > MAX_PACKAGE_XML_BYTES:
            raise ValueError("OPC package XML exceeds the read limit")
        return payload

    def blob_for(self, name: str) -> bytes:
        """Physical-reader interface used by python-docx."""
        return self[name]

    @cached_property
    def content_types(self) -> OpcContentTypes:
        # [Content_Types].xml is the special package item, not an ordinary part.
        return OpcContentTypes(self._read("[Content_Types].xml", metadata=True))

    def rels_xml_for(self, owner_uri: str) -> bytes | None:
        """Project existing internal references onto actual names, without I/O writes."""
        owner = str(owner_uri).lstrip("/")
        if owner:
            # Preserve each loader's existing treatment of missing references.
            if owner not in self:
                return None
            owner = self.canonical_name(owner)
        name = relationship_part_name(owner)
        if opc_part_key(name) not in self._parts:
            return None
        original = self._read(name, metadata=True)
        root = etree.fromstring(original, etree.XMLParser(resolve_entities=False, no_network=True))
        if root.tag != f"{{{_RELS}}}Relationships":
            return original
        changed = False
        for relation in root:
            self._check_cancel()
            if relation.tag != f"{{{_RELS}}}Relationship" or relation.get("TargetMode", "Internal") != "Internal":
                continue
            target = relation.get("Target", "")
            try:
                resolved = resolve_part_target(owner, target)
            except DocxPartError:
                # URI syntax, external/missing targets and unknown modes are not
                # repaired into new accepted relationships by this adapter.
                continue
            if opc_part_key(resolved) not in self._parts:
                continue
            actual = self.canonical_name(resolved)
            if actual == resolved:
                continue
            replacement = posixpath.relpath(actual, posixpath.dirname(owner) or ".")
            relation.set("Target", replacement)
            changed = True
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8") if changed else original
