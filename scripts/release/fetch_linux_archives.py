"""Recover exact APT archives from Ubuntu's pool after snapshot transport failure.

The caller authenticates the pinned InRelease/Packages files and asks APT for a
SHA-256 download plan. This helper changes only the transport for those bytes;
it never changes package versions, sources, signatures or the installation plan.
"""

from __future__ import annotations

import argparse
import hashlib
import os
import re
import shlex
import stat
import tempfile
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import unquote
from urllib.request import HTTPRedirectHandler, build_opener


@dataclass(frozen=True)
class Archive:
    name: str
    pool_path: str
    size: int
    sha256: str


def parse_plan(text: str, snapshot_uri: str) -> list[Archive]:
    if not re.fullmatch(r"https://snapshot\.ubuntu\.com/ubuntu/\d{8}T\d{6}Z/", snapshot_uri):
        raise ValueError("unexpected_snapshot_uri")
    archives: list[Archive] = []
    names: set[str] = set()
    for line in text.splitlines():
        if not line.startswith("'"):
            continue
        fields = shlex.split(line)
        if len(fields) != 4:
            raise ValueError("invalid_archive_plan")
        uri, name, size, checksum = fields
        if not uri.startswith(snapshot_uri):
            raise ValueError("unexpected_archive_origin")
        pool_path = uri.removeprefix(snapshot_uri)
        decoded = unquote(pool_path)
        if (
            not re.fullmatch(r"pool/(main|universe)/[A-Za-z0-9+._/~%-]+\.deb", pool_path)
            or not re.fullmatch(r"pool/(main|universe)/[A-Za-z0-9+._/~%-]+\.deb", decoded)
            or ".." in decoded.split("/")
            or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9.+%_~:-]+\.deb", name)
            or name in names
            or not re.fullmatch(r"[1-9][0-9]*", size)
            or not re.fullmatch(r"SHA256:[a-fA-F0-9]{64}", checksum)
        ):
            raise ValueError("invalid_archive_plan")
        names.add(name)
        archives.append(Archive(name, pool_path, int(size), checksum.removeprefix("SHA256:").lower()))
    if not archives:
        raise ValueError("empty_archive_plan")
    return archives


def _matches(path: Path, archive: Archive) -> bool:
    try:
        metadata = path.lstat()
    except FileNotFoundError:
        return False
    if not stat.S_ISREG(metadata.st_mode):
        raise ValueError("archive_cache_not_regular")
    if metadata.st_size != archive.size:
        return False
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest() == archive.sha256


class _NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        raise ValueError("archive_redirect_refused")


def fetch_archives(archives: list[Archive], directory: Path, *, open_url: Callable[..., Any] | None = None) -> int:
    """Publish only a complete matching file, retaining valid earlier downloads."""
    if open_url is None:
        open_url = build_opener(_NoRedirect()).open
    count = 0
    for archive in archives:
        destination = directory / archive.name
        if _matches(destination, archive):
            continue
        descriptor, name = tempfile.mkstemp(prefix=f".{archive.name}.", suffix=".part", dir=directory)
        temporary = Path(name)
        try:
            with os.fdopen(descriptor, "wb") as stream:
                digest = hashlib.sha256()
                received = 0
                with open_url(f"https://archive.ubuntu.com/ubuntu/{archive.pool_path}", timeout=30) as response:
                    while chunk := response.read(min(1024 * 1024, archive.size - received + 1)):
                        received += len(chunk)
                        if received > archive.size:
                            raise ValueError("archive_size_mismatch")
                        stream.write(chunk)
                        digest.update(chunk)
                if received != archive.size or digest.hexdigest() != archive.sha256:
                    raise ValueError("archive_content_mismatch")
                stream.flush()
                if os.fstat(stream.fileno()).st_size != archive.size:
                    raise ValueError("archive_written_size_mismatch")
                os.fsync(stream.fileno())
            os.replace(temporary, destination)
            count += 1
            print(f"Recovered authenticated Ubuntu archive: {archive.name}", flush=True)
        finally:
            temporary.unlink(missing_ok=True)
    return count


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--snapshot-uri", required=True)
    parser.add_argument("--archives-dir", type=Path, required=True)
    args = parser.parse_args()
    archives = parse_plan(args.plan.read_text(encoding="utf-8"), args.snapshot_uri)
    count = fetch_archives(archives, args.archives_dir)
    print(f"Recovered {count} archives; all {len(archives)} planned files match their size and SHA-256.")


if __name__ == "__main__":
    main()
