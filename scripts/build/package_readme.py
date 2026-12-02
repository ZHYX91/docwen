"""Keep public guide links usable after copying a README into an archive root."""

from __future__ import annotations

import posixpath
import re
from collections.abc import Sequence
from pathlib import Path
from urllib.parse import urlsplit

_REPO = "https://github.com/ZHYX91/docwen/blob/"
_RAW = "https://raw.githubusercontent.com/ZHYX91/docwen/"
_LOCAL_FILES = {"README.md", "LICENSE", "NOTICE.txt", "LICENSE_THIRD_PARTY.txt", "SOURCE_CODE.txt"}
# Protect inline code and rewrite only Markdown links used by the public guides.
_LINK = re.compile(r"(?P<code>`+[^`\n]*`+)|(?P<label>!?\[[^\]\n]*\])\((?P<url>[^()\s]+)\)")


def copy_package_readmes(sources: Sequence[Path], source_root: Path, destination: Path, revision: str) -> None:
    local_guides = {source.relative_to(source_root).as_posix(): source.name for source in sources}
    for source in sources:
        _copy_guide(source, source_root, destination, revision, local_guides)


def _copy_guide(
    source: Path, source_root: Path, destination: Path, revision: str, local_guides: dict[str, str]
) -> None:
    source_dir = source.parent.relative_to(source_root).as_posix()

    def link(match: re.Match[str]) -> str:
        if match["code"]:
            return match[0]
        url = match["url"]
        parts = urlsplit(url)
        if url.startswith(f"{_REPO}main/"):
            relative = url.removeprefix(f"{_REPO}main/")
            path = urlsplit(relative).path
            target = local_guides.get(path)
            if target is not None:
                return f"{match['label']}({target}{relative[len(path) :]})"
        if parts.scheme or parts.netloc or not parts.path:
            return match[0].replace(f"{_REPO}main/", f"{_REPO}{revision}/")
        path = posixpath.normpath(posixpath.join(source_dir, parts.path))
        if path in _LOCAL_FILES:
            target = path
        elif path.startswith("docs/") or path == "CHANGELOG.md":
            base = _RAW if match["label"].startswith("!") else _REPO
            target = f"{base}{revision}/{path}"
        else:
            return match[0]
        destination = url.replace(parts.path, target, 1)
        return f"{match['label']}({destination})"

    result = []
    fence = ""
    for line in source.read_text(encoding="utf-8").splitlines(keepends=True):
        stripped = line.lstrip()
        marker = re.match(r"`{3,}|~{3,}", stripped)
        if fence:
            if stripped.rstrip().startswith(fence) and set(stripped.strip()) == {fence[0]}:
                fence = ""
        elif marker:
            fence = marker[0]
        else:
            line = _LINK.sub(link, line).replace(f'src="{_RAW}main/', f'src="{_RAW}{revision}/')
        result.append(line)
    (destination / source.name).write_text("".join(result), encoding="utf-8", newline="\n")
