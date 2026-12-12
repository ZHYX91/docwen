"""Content-recognizable Machine inputs for planning and routing tests."""

from pathlib import Path
from zipfile import ZipFile

from PIL import Image

from docwen_core.formats import get_media_type
from tests.support.xps import create_minimal_xps


def source_suffix(media_type: str) -> str:
    return next(
        "." + fmt
        for fmt in ("docx", "xlsx", "pdf", "ofd", "xps", "tiff", "png", "jpeg")
        if get_media_type(fmt) == media_type
    )


def write_source(path: Path) -> None:
    suffix = path.suffix
    if suffix == ".docx":
        from docx import Document

        Document().save(path)
    elif suffix == ".xlsx":
        from openpyxl import Workbook

        Workbook().save(path)
    elif suffix == ".xps":
        create_minimal_xps(path)
    elif suffix == ".ofd":
        with ZipFile(path, "w") as archive:
            archive.writestr(
                "OFD.xml",
                '<OFD xmlns="http://www.ofdspec.org/2016"><DocBody><DocRoot>Doc/Document.xml</DocRoot></DocBody></OFD>',
            )
            archive.writestr("Doc/Document.xml", '<Document xmlns="http://www.ofdspec.org/2016"/>')
    elif suffix == ".odt":
        with ZipFile(path, "w") as archive:
            archive.writestr("mimetype", get_media_type("odt"))
            archive.writestr(
                "META-INF/manifest.xml",
                '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">'
                '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
                "</manifest:manifest>",
            )
            archive.writestr(
                "content.xml",
                '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>',
            )
    elif suffix in {".png", ".jpeg", ".jpg", ".tiff", ".tif", ".pdf"}:
        Image.new("RGB", (8, 8), "blue").save(path)
    else:
        path.write_bytes(
            {
                ".md": b"# Source\n",
                ".html": b"<html><body>Source</body></html>",
                ".enex": b"<en-export><note><title>Source</title></note></en-export>",
                ".rtf": b"{\\rtf1 Source}",
            }[suffix]
        )
