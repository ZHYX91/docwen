"""Request-local python-pptx package loader over Core's read-only OPC view."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import TYPE_CHECKING, Any, BinaryIO
from zipfile import is_zipfile

from docwen_core.opc_reader import OpcPackageView

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationObject


def load_presentation(
    source: str | Path | BinaryIO | None = None, *, cancel_check: Callable[[], None] | None = None
) -> PresentationObject:
    """Use the locked loader's graph construction without changing its global factory."""
    from pptx import Presentation
    from pptx.opc.constants import CONTENT_TYPE as CT
    from pptx.opc.package import _PackageLoader
    from pptx.opc.packuri import PACKAGE_URI
    from pptx.package import Package

    if source is None:
        return Presentation()
    if isinstance(source, Path):
        source = str(source)
    if isinstance(source, str) and not is_zipfile(source):
        return Presentation(source)

    class ViewLoader(_PackageLoader):
        @property
        def _package_reader(self) -> Any:
            return view

        @property
        def _content_types(self) -> Any:
            return view.content_types

    with OpcPackageView(source, cancel_check=cancel_check) as view:
        package = Package(source)
        root_relationships, parts = ViewLoader(source, package)._load()
        package._rels.load_from_xml(PACKAGE_URI, root_relationships, parts)
    presentation_part = package.main_document_part
    if presentation_part.content_type not in {CT.PML_PRESENTATION_MAIN, CT.PML_PRES_MACRO_MAIN}:
        raise ValueError(
            f"file '{source}' is not a PowerPoint file, content type is '{presentation_part.content_type}'"
        )
    return presentation_part.presentation
