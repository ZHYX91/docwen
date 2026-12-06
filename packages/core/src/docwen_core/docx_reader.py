"""Local python-docx loading seam; no process-wide patches or input rewrites."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import TYPE_CHECKING, BinaryIO, cast
from zipfile import is_zipfile

from docwen_core.opc_reader import OpcPackageView

if TYPE_CHECKING:
    from docx.document import Document as DocumentObject
    from docx.parts.document import DocumentPart


def load_docx_document(
    source: str | Path | BinaryIO | None = None, *, cancel_check: Callable[[], None] | None = None
) -> DocumentObject:
    """Load a real Document with canonical part identities for the locked reader API.

    The PackageReader/Unmarshaller seam is exercised against the actual locked
    python-docx dependency. It eagerly materializes the graph before the view
    closes, preserving the library's blank-document/stream and save behavior.
    """
    from docx import Document
    from docx.opc.constants import CONTENT_TYPE as CT
    from docx.opc.package import Unmarshaller
    from docx.opc.packuri import PACKAGE_URI
    from docx.opc.part import PartFactory
    from docx.opc.pkgreader import PackageReader
    from docx.package import Package

    if source is None:
        return Document()
    if isinstance(source, Path):
        source = str(source)
    if isinstance(source, str) and not is_zipfile(source):
        # Preserve missing/non-ZIP path errors and expanded-directory behavior.
        return Document(source)
    with OpcPackageView(source, cancel_check=cancel_check) as view:
        content_types = view.content_types
        root_relationships = PackageReader._srels_for(view, PACKAGE_URI)
        parts = PackageReader._load_serialized_parts(view, root_relationships, content_types)
        reader = PackageReader(content_types, root_relationships, parts)
        package = Package()
        Unmarshaller.unmarshal(reader, package, PartFactory)
    document_part = package.main_document_part
    if document_part.content_type != CT.WML_DOCUMENT_MAIN:
        raise ValueError(f"file '{source}' is not a Word file, content type is '{document_part.content_type}'")
    return cast("DocumentPart", document_part).document
