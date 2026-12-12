#!/usr/bin/env python3
"""Build the unsigned Microsoft Store MSIX from a verified Windows payload.

The Store signs an accepted package. This script deliberately does not create
or manage a local signing identity; it binds the package to the exact identity
reserved in Partner Center and emits deterministic submission metadata.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import struct
import subprocess
import sys
import zipfile
from collections.abc import Mapping, Sequence
from pathlib import Path, PurePosixPath, PureWindowsPath
from typing import TYPE_CHECKING, Any, cast
from xml.etree import ElementTree
from xml.sax.saxutils import escape, quoteattr

if TYPE_CHECKING:
    from PIL import Image

_REPO_ROOT = Path(__file__).resolve().parents[2]
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from scripts.icon_pixels import unpremultiply_rgba  # noqa: E402 - standalone script bootstrap
from scripts.release.msix_candidate import extract_candidate  # noqa: E402
from scripts.release.publication_contract import PublicationError, canonical_json, file_identity  # noqa: E402
from scripts.release.publication_destination import NewDestination  # noqa: E402
from scripts.release.publication_download import atomic_record  # noqa: E402
from tools.run_lease import OwnedRunLease, lease_payload, managed_run  # noqa: E402
from tools.workspace_root import WorkspaceRootError, resolve_workspace_root  # noqa: E402

_SEMVER = re.compile(r"^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$")
_FOUR_PART_VERSION = re.compile(r"^\d+\.\d+\.\d+\.\d+$")
_ASSET_SPECS = {
    "StoreLogo.png": ((50, 50), 0.72),
    "StoreLogo.scale-100.png": ((50, 50), 0.72),
    "StoreLogo.scale-125.png": ((63, 63), 0.72),
    "StoreLogo.scale-150.png": ((75, 75), 0.72),
    "StoreLogo.scale-200.png": ((100, 100), 0.72),
    "StoreLogo.scale-400.png": ((200, 200), 0.72),
    "Square44x44Logo.png": ((44, 44), 0.86),
    "Square150x150Logo.png": ((150, 150), 0.64),
    "Square44x44Logo.scale-100.png": ((44, 44), 0.86),
    "Square44x44Logo.scale-125.png": ((55, 55), 0.86),
    "Square44x44Logo.scale-150.png": ((66, 66), 0.86),
    "Square44x44Logo.scale-200.png": ((88, 88), 0.86),
    "Square44x44Logo.scale-400.png": ((176, 176), 0.86),
    "Square150x150Logo.scale-100.png": ((150, 150), 0.64),
    "Square150x150Logo.scale-125.png": ((188, 188), 0.64),
    "Square150x150Logo.scale-150.png": ((225, 225), 0.64),
    "Square150x150Logo.scale-200.png": ((300, 300), 0.64),
    "Square150x150Logo.scale-400.png": ((600, 600), 0.64),
    **{
        f"Square44x44Logo.targetsize-{size}{variant}.png": ((size, size), 1.0)
        for size in (16, 20, 24, 30, 32, 36, 40, 44, 48, 60, 64, 72, 80, 96, 256)
        for variant in ("", "_altform-unplated", "_altform-lightunplated")
    },
}


class MsixBuildError(RuntimeError):
    """A stable, fail-closed MSIX build error."""


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise MsixBuildError(message)


def _as_object(value: object, label: str) -> dict[str, Any]:
    _require(isinstance(value, dict), f"msix_config_{label}_invalid")
    return cast(dict[str, Any], value)


def _as_text(value: object, label: str) -> str:
    _require(isinstance(value, str) and bool(value.strip()), f"msix_config_{label}_invalid")
    return cast(str, value)


def validate_package_version(value: str) -> tuple[int, int, int, int]:
    """Validate the Store's four-part package version contract."""

    _require(_FOUR_PART_VERSION.fullmatch(value) is not None, "msix_package_version_format")
    parts = tuple(int(part) for part in value.split("."))
    _require(len(parts) == 4, "msix_package_version_format")
    _require(all(0 <= part <= 65535 for part in parts), "msix_package_version_range")
    _require(parts[0] != 0, "msix_package_version_major_zero")
    _require(parts[3] == 0, "msix_package_version_revision_nonzero")
    return parts  # type: ignore[return-value]


def _shell_names() -> dict[str, str]:
    localized = {"zh-CN": "DocWen · 博文简记", "zh-TW": "DocWen · 博文簡記"}
    languages = sorted(path.stem.replace("_", "-") for path in (_REPO_ROOT / "i18n/locales").glob("*.toml"))
    _require({"zh-CN", "zh-TW", "en-US"}.issubset(languages), "msix_shell_locales_missing")
    return {language: localized.get(language, "DocWen") for language in languages}


def read_config(path: Path) -> dict[str, Any]:
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise MsixBuildError("msix_config_unreadable") from exc

    config = _as_object(raw, "root")
    expected_keys = {
        "schemaVersion",
        "storeId",
        "sourceVersion",
        "packageVersion",
        "identity",
        "application",
        "target",
        "languages",
        "excludedPayloadPaths",
        "assetName",
        "reproducibilityEpoch",
    }
    _require(set(config) == expected_keys, "msix_config_keys")
    _require(config["schemaVersion"] == 1, "msix_config_schema_version")
    _require(_as_text(config["storeId"], "store_id") == "9NR2211SJH97", "msix_config_store_id")

    source_version = _as_text(config["sourceVersion"], "source_version")
    _require(_SEMVER.fullmatch(source_version) is not None, "msix_config_source_version")
    validate_package_version(_as_text(config["packageVersion"], "package_version"))

    identity = _as_object(config["identity"], "identity")
    _require(set(identity) == {"name", "publisher", "publisherDisplayName"}, "msix_config_identity_keys")
    _require(_as_text(identity["name"], "identity_name") == "ZHYX.DocWen", "msix_config_identity_name")
    _require(
        _as_text(identity["publisher"], "identity_publisher") == "CN=9E46E7F1-F057-4B88-BF71-7C9CB77AF9C6",
        "msix_config_identity_publisher",
    )
    _as_text(identity["publisherDisplayName"], "publisher_display_name")

    application = _as_object(config["application"], "application")
    _require(
        set(application) == {"id", "displayName", "description", "executable", "cliExecutable", "cliAlias"},
        "msix_config_application_keys",
    )
    _require(application["id"] == "DocWen" and application["displayName"] == "DocWen", "msix_config_application_name")
    for key in application:
        _as_text(application[key], f"application_{key}")
    _require(
        str(application["executable"]).casefold() != str(application["cliExecutable"]).casefold(), "msix_exes_distinct"
    )
    _require(str(application["cliAlias"]).casefold().endswith(".exe"), "msix_cli_alias_extension")

    target = _as_object(config["target"], "target")
    _require(set(target) == {"architecture", "minVersion", "maxVersionTested"}, "msix_config_target_keys")
    _require(target["architecture"] == "x64", "msix_config_architecture")
    _as_text(target["minVersion"], "min_version")
    _as_text(target["maxVersionTested"], "max_version_tested")

    languages = config["languages"]
    supported_languages = set(_shell_names())
    _require(
        isinstance(languages, list)
        and all(isinstance(language, str) for language in languages)
        and bool(supported_languages)
        and len(languages) == len(supported_languages)
        and set(languages) == supported_languages,
        "msix_config_languages",
    )
    excluded = config["excludedPayloadPaths"]
    _require(
        excluded == ["_internal/docx/templates/default-docx-template"],
        "msix_config_excluded_payload_paths",
    )
    asset = _as_text(config["assetName"], "asset_name")
    _require(
        asset.endswith(".msix") and PureWindowsPath(asset).name == asset and ":" not in asset,
        "msix_config_asset_name",
    )
    epoch = config["reproducibilityEpoch"]
    _require(isinstance(epoch, int) and epoch > 0, "msix_config_reproducibility_epoch")
    return config


def render_manifest(config: Mapping[str, Any]) -> str:
    identity = config["identity"]
    application = config["application"]
    target = config["target"]
    resources = "\n".join(f"    <Resource Language={quoteattr(str(language))} />" for language in config["languages"])
    values = {
        "identity_name": quoteattr(str(identity["name"])),
        "publisher": quoteattr(str(identity["publisher"])),
        "package_version": quoteattr(str(config["packageVersion"])),
        "architecture": quoteattr(str(target["architecture"])),
        "display_name": escape(str(application["displayName"])),
        "publisher_display_name": escape(str(identity["publisherDisplayName"])),
        "min_version": quoteattr(str(target["minVersion"])),
        "max_version": quoteattr(str(target["maxVersionTested"])),
        "application_id": quoteattr(str(application["id"])),
        "executable": quoteattr(str(application["executable"])),
        "description": quoteattr(str(application["description"])),
        "cli_executable": quoteattr(str(application["cliExecutable"])),
        "cli_alias": quoteattr(str(application["cliAlias"])),
    }
    return f"""<?xml version="1.0" encoding="utf-8"?>
<Package
  xmlns="http://schemas.microsoft.com/appx/manifest/foundation/windows10"
  xmlns:uap="http://schemas.microsoft.com/appx/manifest/uap/windows10"
  xmlns:uap5="http://schemas.microsoft.com/appx/manifest/uap/windows10/5"
  xmlns:desktop4="http://schemas.microsoft.com/appx/manifest/desktop/windows10/4"
  xmlns:rescap="http://schemas.microsoft.com/appx/manifest/foundation/windows10/restrictedcapabilities"
  IgnorableNamespaces="uap uap5 desktop4 rescap">
  <Identity Name={values["identity_name"]} Publisher={values["publisher"]}
    Version={values["package_version"]} ProcessorArchitecture={values["architecture"]} />
  <Properties>
    <DisplayName>{values["display_name"]}</DisplayName>
    <PublisherDisplayName>{values["publisher_display_name"]}</PublisherDisplayName>
    <Logo>assets\\msix\\StoreLogo.png</Logo>
  </Properties>
  <Resources>
{resources}
  </Resources>
  <Dependencies>
    <TargetDeviceFamily Name="Windows.Desktop" MinVersion={values["min_version"]}
      MaxVersionTested={values["max_version"]} />
  </Dependencies>
  <Applications>
    <Application Id={values["application_id"]} Executable={values["executable"]}
      EntryPoint="Windows.FullTrustApplication" desktop4:SupportsMultipleInstances="true">
      <uap:VisualElements DisplayName="ms-resource:AppDisplayName"
        Description={values["description"]} BackgroundColor="transparent"
        Square150x150Logo="assets\\msix\\Square150x150Logo.png"
        Square44x44Logo="assets\\msix\\Square44x44Logo.png">
        <uap:DefaultTile ShortName="ms-resource:AppDisplayName">
          <uap:ShowNameOnTiles>
            <uap:ShowOn Tile="square150x150Logo" />
          </uap:ShowNameOnTiles>
        </uap:DefaultTile>
      </uap:VisualElements>
      <Extensions>
        <uap5:Extension Category="windows.appExecutionAlias" Executable={values["cli_executable"]}
          EntryPoint="Windows.FullTrustApplication">
          <uap5:AppExecutionAlias desktop4:Subsystem="console">
            <uap5:ExecutionAlias Alias={values["cli_alias"]} />
          </uap5:AppExecutionAlias>
        </uap5:Extension>
      </Extensions>
    </Application>
  </Applications>
  <Capabilities>
    <rescap:Capability Name="runFullTrust" />
  </Capabilities>
</Package>
"""


def _copy_payload(payload_root: Path, staging_root: Path, config: Mapping[str, Any]) -> None:
    _require(payload_root.is_dir(), "msix_payload_root_missing")
    _require(not (payload_root / "AppxManifest.xml").exists(), "msix_payload_manifest_preexisting")
    application = config["application"]
    for executable_key in ("executable", "cliExecutable"):
        _require((payload_root / application[executable_key]).is_file(), f"msix_payload_{executable_key}_missing")

    for source in payload_root.rglob("*"):
        _require(
            not source.is_symlink() and not getattr(source.lstat(), "st_file_attributes", 0) & 0x400,
            "msix_payload_links_forbidden",
        )
    shutil.copytree(payload_root, staging_root)

    for relative_text in config["excludedPayloadPaths"]:
        relative = PurePosixPath(relative_text)
        _require(not relative.is_absolute() and ".." not in relative.parts, "msix_excluded_payload_path_invalid")
        excluded_path = staging_root.joinpath(*relative.parts)
        _require(excluded_path.is_dir() and not excluded_path.is_symlink(), "msix_excluded_payload_path_missing")
        shutil.rmtree(excluded_path)
    _require(
        (staging_root / "_internal" / "docx" / "templates" / "default.docx").is_file(),
        "msix_default_docx_missing",
    )


def _write_assets(staging_root: Path) -> None:
    from PIL import Image

    candidates = (staging_root / "assets" / "icon.svg", _REPO_ROOT / "assets" / "icon.svg")
    icon_path = next((path for path in candidates if path.is_file()), None)
    _require(icon_path is not None, "msix_icon_svg_source_missing")
    icon_path = cast(Path, icon_path)
    output_root = staging_root / "assets" / "msix"
    output_root.mkdir(parents=True, exist_ok=True)

    for name, (size, fill_ratio) in _ASSET_SPECS.items():
        canvas = Image.new("RGBA", size, (0, 0, 0, 0))
        content_size = (
            max(1, round(size[0] * fill_ratio)),
            max(1, round(size[1] * fill_ratio)),
        )
        rendered = _render_svg_icon(icon_path, content_size)
        offset = ((size[0] - rendered.width) // 2, (size[1] - rendered.height) // 2)
        canvas.alpha_composite(rendered, offset)
        canvas.save(output_root / name, format="PNG", optimize=False, compress_level=9)


def _render_svg_icon(svg_path: Path, size: tuple[int, int]) -> Image.Image:
    """Render one MSIX asset directly from the canonical SVG source."""

    from PIL import Image
    from PySide6.QtCore import QRectF, Qt
    from PySide6.QtGui import QImage, QPainter
    from PySide6.QtSvg import QSvgRenderer

    renderer = QSvgRenderer(svg_path.read_bytes())
    _require(renderer.isValid(), "msix_icon_svg_invalid")
    image = QImage(size[0], size[1], QImage.Format.Format_RGBA8888_Premultiplied)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    renderer.render(painter, QRectF(0, 0, size[0], size[1]))
    painter.end()

    return Image.frombytes(
        "RGBA",
        size,
        unpremultiply_rgba(bytes(image.constBits())),
        "raw",
        "RGBA",
        image.bytesPerLine(),
        1,
    )


def _sanitize_stripped_pe_certificates(staging_root: Path) -> tuple[str, ...]:
    """Clear certificate table pointers whose signature bytes were stripped.

    Some standalone CPython distributions retain a PE security-directory entry
    after removing the certificate blob from Tcl/Tk DLLs. Windows can execute
    those DLLs, but SignTool refuses to sign any MSIX containing them with
    ``0x800700C1``. Clearing an entry is safe only when it starts exactly at EOF;
    any other malformed certificate table fails closed.
    """

    sanitized: list[str] = []
    for path in sorted(candidate for candidate in staging_root.rglob("*") if candidate.is_file()):
        file_size = path.stat().st_size
        if file_size < 64:
            continue
        with path.open("rb") as stream:
            if stream.read(2) != b"MZ":
                continue
            stream.seek(0x3C)
            pe_offset_bytes = stream.read(4)
            _require(len(pe_offset_bytes) == 4, "msix_pe_header_truncated")
            pe_offset = struct.unpack("<I", pe_offset_bytes)[0]
            _require(pe_offset + 24 <= file_size, "msix_pe_header_invalid")
            stream.seek(pe_offset)
            _require(stream.read(4) == b"PE\0\0", "msix_pe_signature_invalid")
            coff_header = stream.read(20)
            _require(len(coff_header) == 20, "msix_pe_header_truncated")
            optional_size = struct.unpack_from("<H", coff_header, 16)[0]
            optional_offset = pe_offset + 24
            _require(optional_offset + optional_size <= file_size, "msix_pe_optional_header_invalid")
            stream.seek(optional_offset)
            magic_bytes = stream.read(2)
            _require(len(magic_bytes) == 2, "msix_pe_optional_header_truncated")
            magic = struct.unpack("<H", magic_bytes)[0]
            if magic == 0x10B:
                data_directory_offset = 96
                directory_count_offset = 92
            elif magic == 0x20B:
                data_directory_offset = 112
                directory_count_offset = 108
            else:
                raise MsixBuildError("msix_pe_optional_header_magic")
            _require(
                optional_size >= directory_count_offset + 4,
                "msix_pe_optional_header_directories_missing",
            )
            stream.seek(optional_offset + directory_count_offset)
            directory_count = struct.unpack("<I", stream.read(4))[0]
            if directory_count <= 4:
                continue
            security_entry_offset = optional_offset + data_directory_offset + (4 * 8)
            _require(
                security_entry_offset + 8 <= optional_offset + optional_size,
                "msix_pe_security_directory_missing",
            )
            stream.seek(security_entry_offset)
            certificate_offset, certificate_size = struct.unpack("<II", stream.read(8))

        if certificate_offset == 0 and certificate_size == 0:
            continue
        relative = path.relative_to(staging_root).as_posix()
        if certificate_offset == file_size and certificate_size > 0:
            with path.open("r+b") as stream:
                stream.seek(security_entry_offset)
                stream.write(b"\0" * 8)
            sanitized.append(relative)
            continue
        _require(
            certificate_offset > 0 and certificate_size >= 8 and certificate_offset + certificate_size <= file_size,
            f"msix_pe_certificate_table_corrupt:{relative}",
        )
    return tuple(sanitized)


def prepare_layout(payload_root: Path, staging_root: Path, config: Mapping[str, Any]) -> tuple[str, ...]:
    _copy_payload(payload_root, staging_root, config)
    sanitized = _sanitize_stripped_pe_certificates(staging_root)
    _write_assets(staging_root)
    (staging_root / "AppxManifest.xml").write_text(render_manifest(config), encoding="utf-8", newline="\n")
    return sanitized


def _normalize_timestamps(root: Path, epoch: int) -> None:
    paths = sorted(root.rglob("*"), key=lambda path: len(path.parts), reverse=True)
    for path in paths:
        os.utime(path, (epoch, epoch))
    os.utime(root, (epoch, epoch))


def _safe_work_path(path: Path) -> Path:
    candidate = path.absolute()
    for parent in (candidate, *candidate.parents):
        try:
            info = parent.lstat()
        except FileNotFoundError:
            continue
        _require(
            not stat.S_ISLNK(info.st_mode) and not getattr(info, "st_file_attributes", 0) & 0x400,
            "msix_work_path_link_forbidden",
        )
    resolved = candidate.resolve(strict=False)
    _require(resolved != Path(resolved.anchor) and resolved != Path.home().resolve(), "msix_work_root_too_broad")
    _require(
        not resolved.is_relative_to(_REPO_ROOT) and not _REPO_ROOT.is_relative_to(resolved),
        "msix_work_root_overlaps_source",
    )
    try:
        workspace = resolve_workspace_root(_REPO_ROOT)
    except WorkspaceRootError:
        _require(
            _REPO_ROOT.parent.name.casefold() != "repos" and not os.environ.get("DOCWEN_WORKSPACE_ROOT"),
            "msix_governed_workspace_missing",
        )
        workspace = None
    if workspace is not None:
        _require(
            resolved.is_relative_to(workspace / "temp") and resolved != workspace / "temp",
            "msix_work_root_outside_workspace_temp",
        )
    return resolved


def _create_work_root(path: Path) -> OwnedRunLease:
    root = _safe_work_path(path)
    _require(not root.exists(), "msix_work_root_already_exists")
    root.mkdir(parents=True)
    identity = root.lstat()
    owner = "docwen.release.msix"
    payload = lease_payload(root, owner=owner, kind="msix-build-work")
    content = canonical_json(payload)
    _require(
        _safe_work_path(root) == root
        and stat.S_ISDIR(identity.st_mode)
        and identity.st_ino != 0
        and os.path.samestat(identity, root.lstat()),
        "msix_work_identity_changed",
    )
    with (root / ".docwen-temp-lease.json").open("xb") as stream:
        marker_identity = os.fstat(stream.fileno())
        stream.write(content)
        stream.flush()
        os.fsync(stream.fileno())
    work = OwnedRunLease(root, identity, marker_identity, payload, owner, content)
    _verify_work(work)
    return work


def _verify_work(work: OwnedRunLease, *, allow_missing_marker: bool = False) -> None:
    _require(_safe_work_path(work.root) == work.root, "msix_work_identity_changed")
    work.check_root()
    try:
        current = work.marker.lstat()
    except FileNotFoundError:
        if allow_missing_marker:
            return
        raise
    _require(
        stat.S_ISREG(current.st_mode)
        and not getattr(current, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
        and current.st_nlink == 1
        and current.st_ino != 0
        and os.path.samestat(current, work.marker_identity)
        and work.marker.read_bytes() == work.marker_content,
        "msix_work_lease_changed",
    )


def _finish_work_root(work: OwnedRunLease, *, state: str) -> None:
    try:
        _verify_work(work)
        work.save(state)
        _verify_work(work)
    except (OSError, ValueError, MsixBuildError) as error:
        work.record_recovery(error, "terminal-recording", outcome=state, recording_error=error)
        raise
    if state != "completed-success":
        return

    # Only a partially completed rmtree can justify restoring a missing
    # marker. Keep the original directory pinned throughout that recovery.
    recorded = False
    try:
        with work.pin_root():
            _verify_work(work)
            try:
                shutil.rmtree(work.root)
            except (OSError, KeyboardInterrupt) as error:
                try:
                    _verify_work(work, allow_missing_marker=True)
                    work.save("retained-cleanup-failure", restore_missing=True)
                    _verify_work(work)
                    recorded = True
                except (OSError, ValueError, MsixBuildError) as secondary:
                    work.report_secondary(error, secondary)
                raise
    except (OSError, ValueError, MsixBuildError, KeyboardInterrupt) as error:
        if not recorded:
            work.record_recovery(error, "cleanup-recording", outcome=state, recording_error=error)
        raise


def find_makeappx(explicit: Path | None = None) -> Path:
    candidates: list[Path] = []
    if explicit is not None:
        candidates.append(explicit)
    from_environment = os.environ.get("MAKEAPPX_EXE")
    if from_environment:
        candidates.append(Path(from_environment))

    program_files_x86 = os.environ.get("PROGRAMFILES(X86)")
    if program_files_x86:
        sdk_bin = Path(program_files_x86) / "Windows Kits" / "10" / "bin"
        if sdk_bin.is_dir():
            candidates.extend(
                sorted(sdk_bin.glob("10.*.*/x64/makeappx.exe"), key=lambda path: path.parts[-3], reverse=True)
            )
    on_path = shutil.which("makeappx.exe")
    if on_path:
        candidates.append(Path(on_path))

    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise MsixBuildError("makeappx_not_found")


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _write_shell_strings(staging_root: Path) -> list[Path]:
    """Provide only MakePri inputs. Compiled strings ship inside resources.pri."""
    strings = staging_root / "Strings"
    strings.mkdir()
    files = []
    for language, name in _shell_names().items():
        path = strings / language / "Resources.resw"
        path.parent.mkdir()
        root = ElementTree.Element("root")
        entry = ElementTree.SubElement(root, "data", name="AppDisplayName")
        ElementTree.SubElement(entry, "value").text = name
        with path.open("xb") as stream:
            ElementTree.ElementTree(root).write(stream, encoding="utf-8", xml_declaration=True)
        files.append(path)
    return files


def _verify_shell_index(dump: Path) -> None:
    """Fail closed if the SDK indexed loose string files or lost a language or logo."""
    names: dict[str, str] = {}
    icons: set[str] = set()
    for resource in ElementTree.parse(dump).iter("NamedResource"):
        uri = resource.get("uri", "")
        if "/Files/assets/msix/" in uri:
            icons.update(node.findtext("Value", "") for node in resource.findall("Candidate"))
            continue
        _require(uri.casefold().endswith("/resources/appdisplayname"), "msix_unexpected_shell_resource")
        for candidate in resource.findall("Candidate"):
            languages = [
                q.get("value", "").casefold() for q in candidate.iter("Qualifier") if q.get("name") == "Language"
            ]
            _require(len(languages) == 1, "msix_shell_language_missing")
            language = languages[0]
            _require(language not in names, "msix_shell_language_duplicate")
            names[language] = candidate.findtext("Value", "")
    _require(names == {tag.casefold(): name for tag, name in _shell_names().items()}, "msix_shell_names_mismatch")
    _require({f"assets\\msix\\{name}" for name in _ASSET_SPECS} <= icons, "msix_shell_icons_missing")


def write_resource_index(staging_root: Path, lease: OwnedRunLease, makepri: Path) -> None:
    """Index Shell names and icons together in one language- and scale-aware PRI.

    Keep the SDK-generated defaults but index only the Shell assets. Python
    payload paths are not Windows localized resources. Do not split scale
    resources out of the single Store package.
    """
    _require(makepri.is_file(), "makepri_not_found")
    work = lease.root
    config_path = work / "priconfig.xml"

    def run(arguments: list[str]) -> None:
        _verify_work(lease)
        completed = subprocess.run(
            [str(makepri), *arguments],
            cwd=work,
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
        )
        _require(completed.returncode == 0, f"makepri_failed:{completed.stdout}:{completed.stderr}")

    run(["createconfig", "/cf", str(config_path), "/dq", "en-US", "/o"])
    _verify_work(lease)
    tree = ElementTree.parse(config_path)
    root = tree.getroot()
    for packaging in root.findall("packaging"):
        root.remove(packaging)
    index = root.find("index")
    _require(index is not None, "makepri_config_index_missing")
    assert index is not None
    index.set("root", "")
    # Starting a folder pass at assets/msix strips that prefix from the
    # logical resource names. ResFiles preserves package-relative names while
    # avoiding an index of the unrelated Python payload.
    # PRI physical paths are consumed by native Appx readers, which reject "/".
    # Logical resource URIs are independently generated with forward slashes.
    strings = _write_shell_strings(staging_root)
    icons = sorted((staging_root / "assets/msix").glob("*.png"))
    resource_list = staging_root / "docwen-shell.resfiles"
    with resource_list.open("x", encoding="utf-8") as stream:
        stream.write(
            "\n".join(str(path.relative_to(staging_root)).replace("/", "\\") for path in [*icons, *strings]) + "\n"
        )
    index.set("startIndexAt", resource_list.name)
    for indexer in index.findall("indexer-config"):
        index.remove(indexer)
    ElementTree.SubElement(index, "indexer-config", {"type": "RESFILES", "qualifierDelimiter": "."})
    ElementTree.SubElement(index, "indexer-config", {"type": "RESW", "convertDotsToSlashes": "true"})
    tree.write(config_path, encoding="utf-8", xml_declaration=True)
    run(["new", "/pr", str(staging_root), "/cf", str(config_path), "/of", str(staging_root / "resources.pri"), "/o"])
    _verify_work(lease)
    pri = staging_root / "resources.pri"
    _require(pri.is_file(), "makepri_output_missing")
    dump = work / "shell-pri.xml"
    run(["dump", "/if", str(pri), "/of", str(dump), "/dt", "detailed"])
    _verify_work(lease)
    _verify_shell_index(dump)
    resource_list.unlink()
    for path in strings:
        path.unlink()
        path.parent.rmdir()
    (staging_root / "Strings").rmdir()


def package_content_identity(path: Path) -> tuple[int, str]:
    """Hash package paths and uncompressed bytes while ignoring ZIP timestamps."""

    package_digest = hashlib.sha256()
    seen: set[str] = set()
    with zipfile.ZipFile(path) as package:
        entries = package.infolist()
        for entry in entries:
            _require(entry.filename not in seen, "msix_package_duplicate_entry")
            seen.add(entry.filename)
            name_bytes = entry.filename.encode("utf-8")
            package_digest.update(len(name_bytes).to_bytes(4, "big"))
            package_digest.update(name_bytes)
            package_digest.update(entry.file_size.to_bytes(8, "big"))
            entry_digest = hashlib.sha256()
            with package.open(entry, "r") as stream:
                for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                    entry_digest.update(chunk)
            package_digest.update(entry_digest.digest())
    return len(entries), package_digest.hexdigest()


def _package_destination(path: Path | NewDestination) -> NewDestination:
    return NewDestination.bind(path, "msix_output_must_be_new_outside_work", MsixBuildError)


def _metadata_destination(path: Path | NewDestination | None) -> NewDestination | None:
    return NewDestination.bind(path, "msix_metadata_output_must_be_new", MsixBuildError) if path is not None else None


def build_msix(
    *,
    payload_root: Path | None,
    output: Path,
    work_root: Path,
    config: Mapping[str, Any],
    makeappx: Path,
    portable_zip: Path | None = None,
    candidate_receipt: Path | None = None,
    metadata_output: Path | None = None,
    packaging_commit: str | None = None,
) -> dict[str, object]:
    _require((payload_root is not None) != (portable_zip is not None), "msix_requires_one_payload_source")
    _require((portable_zip is None) == (candidate_receipt is None), "msix_candidate_receipt_required_with_archive")
    receipt = _metadata_destination(metadata_output)
    if receipt is not None:
        _require(
            not receipt.path.is_relative_to(work_root.absolute()),
            "msix_metadata_must_be_outside_work",
        )
    work = _create_work_root(work_root)
    try:
        destination = _package_destination(output)
        _require(not destination.under(work.root_identity), "msix_output_must_be_new_outside_work")
        if receipt is not None:
            _require(not receipt.under(work.root_identity), "msix_metadata_must_be_outside_work")
        result = _build_msix(
            payload_root=payload_root,
            output=destination.path,
            work=work,
            config=config,
            makeappx=makeappx,
            portable_zip=portable_zip,
            candidate_receipt=candidate_receipt,
        )
        if packaging_commit is not None:
            _require(re.fullmatch(r"[0-9a-f]{40}", packaging_commit) is not None, "msix_packaging_commit_invalid")
            result["packagingCommit"] = packaging_commit
        _verify_work(work)
        _publish_msix(
            built=work.root / "built.msix",
            output=destination,
            metadata=result,
            metadata_output=receipt,
        )
    except BaseException as error:
        try:
            _finish_work_root(
                work,
                state="retained-interrupted" if isinstance(error, KeyboardInterrupt) else "retained-failure",
            )
        except (OSError, ValueError, MsixBuildError) as lease_error:
            error.add_note(f"Could not record retained MSIX work: {lease_error}")
        raise
    _finish_work_root(work, state="completed-success")
    return result


def _build_msix(
    *,
    payload_root: Path | None,
    output: Path,
    work: OwnedRunLease,
    config: Mapping[str, Any],
    makeappx: Path,
    portable_zip: Path | None,
    candidate_receipt: Path | None,
) -> dict[str, object]:
    candidate = None
    if portable_zip is not None:
        assert candidate_receipt is not None
        payload_root = work.root / "portable"
        candidate = extract_candidate(
            portable_zip, candidate_receipt, payload_root, version=str(config["sourceVersion"])
        )
    assert payload_root is not None
    _verify_work(work)
    staging_root = work.root / "staging"
    sanitized_pe_certificates = prepare_layout(payload_root.resolve(), staging_root, config)

    write_resource_index(staging_root, work, makeappx.with_name("makepri.exe"))
    _normalize_timestamps(staging_root, int(config["reproducibilityEpoch"]))
    _verify_work(work)
    built = work.root / "built.msix"
    completed = subprocess.run(
        [str(makeappx), "pack", "/d", str(staging_root), "/p", str(built)],
        check=False,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=600,
    )
    if completed.returncode != 0:
        details = (completed.stdout + "\n" + completed.stderr).strip()
        raise MsixBuildError(f"makeappx_failed:{completed.returncode}:{details}")
    _verify_work(work)
    _require(built.is_file(), "msix_output_missing")
    from scripts.release.msix_layout import verify_layout

    verified_staged_files = verify_layout(built, staging_root)
    entry_count, content_sha256 = package_content_identity(built)
    return {
        "schemaVersion": 1,
        "storeId": config["storeId"],
        "identity": config["identity"],
        "sourceVersion": config["sourceVersion"],
        "packageVersion": config["packageVersion"],
        "assetName": output.name,
        "bytes": built.stat().st_size,
        "sha256": _sha256(built),
        "entryCount": entry_count,
        "contentSha256": content_sha256,
        "verifiedStagedFiles": verified_staged_files,
        "sanitizedPeCertificateDirectories": list(sanitized_pe_certificates),
        **({"sourceCandidate": candidate} if candidate is not None else {}),
    }


def _publish_msix(
    *,
    built: Path,
    output: Path | NewDestination,
    metadata: Mapping[str, object],
    metadata_output: Path | NewDestination | None,
) -> None:
    """Publish verified bytes and requested metadata under one owned lease.

    The same-filesystem staging copy is never a final package. A failed optional
    receipt keeps the complete package together with exact recovery identities.
    """
    destination = _package_destination(output)
    receipt = _metadata_destination(metadata_output)
    if receipt is not None:
        _require(
            not receipt.path.is_relative_to(destination.path) and not destination.path.is_relative_to(receipt.path),
            "msix_metadata_output_conflicts_with_package",
        )
        metadata_output = receipt.path
    output = destination.check(create_parents=True)
    identity = file_identity(built)
    _require(identity == {"bytes": metadata["bytes"], "sha256": metadata["sha256"]}, "msix_built_identity_changed")
    with managed_run(
        output.parent, prefix=".docwen-msix-publish-", owner="docwen.release.msix", kind="msix-publication"
    ) as publication:
        staged = publication.root / output.name
        recovery = {
            "package": {"path": str(output), **identity},
            "metadata": {"path": str(metadata_output), "content": dict(metadata)} if metadata_output else None,
            "source": str(built),
        }
        atomic_record(publication.root / "publication.json", canonical_json(recovery))
        with built.open("rb") as source, staged.open("xb") as target:
            shutil.copyfileobj(source, target)
            target.flush()
            os.fsync(target.fileno())
        _require(file_identity(staged) == identity, "msix_output_copy_mismatch")
        # Exclusive linking exposes all verified bytes at once and cannot
        # overwrite a destination created after the initial admission check.
        if receipt is not None:
            receipt.check(create_parents=True)
        os.link(staged, destination.check())
        if receipt is not None:
            _write_metadata(receipt.check(), metadata)
        _require(file_identity(output) == identity, "msix_published_identity_changed")


def _write_metadata(path: Path, metadata: Mapping[str, object]) -> None:
    atomic_record(path, canonical_json(metadata))


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    source_group = parser.add_mutually_exclusive_group(required=True)
    source_group.add_argument("--payload-root", type=Path)
    source_group.add_argument("--portable-zip", type=Path)
    parser.add_argument("--candidate-receipt", type=Path)
    parser.add_argument("--config", type=Path, required=True)
    output_group = parser.add_mutually_exclusive_group(required=True)
    output_group.add_argument("--output", type=Path)
    output_group.add_argument("--output-root", type=Path)
    parser.add_argument("--work-root", type=Path, required=True)
    parser.add_argument("--source-version", required=True)
    parser.add_argument("--makeappx", type=Path)
    parser.add_argument("--metadata-output", type=Path)
    parser.add_argument("--packaging-commit", help="Exact source commit of the packaging workflow")
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        if args.packaging_commit is not None:
            _require(re.fullmatch(r"[0-9a-f]{40}", args.packaging_commit) is not None, "msix_packaging_commit_invalid")
        config = read_config(args.config.resolve())
        _require(args.source_version == config["sourceVersion"], "msix_source_version_mismatch")
        output = args.output or (args.output_root / config["assetName"])
        makeappx = find_makeappx(args.makeappx)
        metadata = build_msix(
            payload_root=args.payload_root,
            output=output,
            work_root=args.work_root,
            config=config,
            makeappx=makeappx,
            portable_zip=args.portable_zip,
            candidate_receipt=args.candidate_receipt,
            metadata_output=args.metadata_output,
            packaging_commit=args.packaging_commit,
        )
    except (MsixBuildError, PublicationError, OSError, ValueError, subprocess.SubprocessError) as exc:
        print(str(exc), file=sys.stderr)
        return 1

    print(json.dumps(metadata, ensure_ascii=False, sort_keys=True))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
