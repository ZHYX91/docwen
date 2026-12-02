"""Ubuntu transport recovery must preserve the authenticated archive identity."""

from __future__ import annotations

import hashlib
from io import BytesIO
from pathlib import Path

import pytest
from scripts.release.fetch_linux_archives import Archive, fetch_archives, parse_plan

pytestmark = pytest.mark.unit
SNAPSHOT = "https://snapshot.ubuntu.com/ubuntu/20260909T000000Z/"
CONTENT = b"actual archive bytes"
ARCHIVE = Archive(
    "sample_1.0_amd64.deb", "pool/main/s/sample/sample_1.0_amd64.deb", len(CONTENT), hashlib.sha256(CONTENT).hexdigest()
)


def _plan(archive: Archive = ARCHIVE) -> str:
    return f"'{SNAPSHOT}{archive.pool_path}' {archive.name} {archive.size} SHA256:{archive.sha256}\n"


def test_plan_retains_the_exact_signed_identity() -> None:
    assert parse_plan("APT download plan\n" + _plan(), SNAPSHOT) == [ARCHIVE]


@pytest.mark.parametrize(
    "change",
    [
        lambda text: text.replace(SNAPSHOT, "https://example.invalid/"),
        lambda text: text.replace("pool/main/s/", "pool/main/../"),
        lambda text: text.replace("pool/main/s/", "pool/main/%2e%2e/"),
        lambda text: text.replace("sample_1.0_amd64.deb ", "../outside.deb "),
        lambda text: text.replace("SHA256:", "MD5Sum:"),
        lambda text: text + text,
        lambda text: "APT reported an error\n",
    ],
)
def test_invalid_or_ambiguous_plan_is_rejected(change) -> None:
    with pytest.raises(ValueError):
        parse_plan(change(_plan()), SNAPSHOT)


def test_recovery_writes_verified_bytes_and_reuses_the_complete_archive(tmp_path: Path) -> None:
    urls: list[str] = []

    def download(url: str, **_kwargs):
        urls.append(url)
        return BytesIO(CONTENT)

    assert fetch_archives([ARCHIVE], tmp_path, open_url=download) == 1
    assert (tmp_path / ARCHIVE.name).read_bytes() == CONTENT
    assert fetch_archives([ARCHIVE], tmp_path, open_url=download) == 0
    assert urls == [f"https://archive.ubuntu.com/ubuntu/{ARCHIVE.pool_path}"]
    assert list(tmp_path.iterdir()) == [tmp_path / ARCHIVE.name]


@pytest.mark.parametrize("received", [CONTENT[:-1], CONTENT + b"overflow", b"x" * len(CONTENT)])
def test_wrong_size_or_digest_does_not_replace_the_previous_archive(tmp_path: Path, received: bytes) -> None:
    target = tmp_path / ARCHIVE.name
    target.write_bytes(b"previous incomplete download")
    with pytest.raises(ValueError):
        fetch_archives([ARCHIVE], tmp_path, open_url=lambda *_a, **_kw: BytesIO(received))
    assert target.read_bytes() == b"previous incomplete download"
    assert list(tmp_path.iterdir()) == [target]


def test_network_failure_keeps_completed_peers_and_removes_the_partial_file(tmp_path: Path) -> None:
    first = Archive("earlier.deb", ARCHIVE.pool_path, ARCHIVE.size, ARCHIVE.sha256)
    (tmp_path / first.name).write_bytes(CONTENT)

    class FailedRead(BytesIO):
        def read(self, size=-1):
            if self.tell():
                raise OSError("connection interrupted")
            return super().read(4)

    with pytest.raises(OSError, match="interrupted"):
        fetch_archives([first, ARCHIVE], tmp_path, open_url=lambda *_a, **_kw: FailedRead(CONTENT))
    assert (tmp_path / first.name).read_bytes() == CONTENT
    assert list(tmp_path.iterdir()) == [tmp_path / first.name]


def test_cache_symlink_is_rejected_without_changing_its_target(tmp_path: Path) -> None:
    outside = tmp_path / "outside"
    outside.write_bytes(CONTENT)
    try:
        (tmp_path / ARCHIVE.name).symlink_to(outside)
    except OSError as error:
        pytest.skip(f"file symlinks are unavailable: {error}")
    with pytest.raises(ValueError, match="not_regular"):
        fetch_archives([ARCHIVE], tmp_path, open_url=lambda *_a, **_kw: BytesIO(CONTENT))
    assert outside.read_bytes() == CONTENT


def test_failed_flush_durability_check_never_replaces_an_earlier_download(tmp_path: Path, monkeypatch) -> None:
    from scripts.release import fetch_linux_archives

    target = tmp_path / ARCHIVE.name
    target.write_bytes(b"earlier incomplete download")

    def fail_sync(_descriptor):
        raise OSError("storage synchronization failed")

    monkeypatch.setattr(fetch_linux_archives.os, "fsync", fail_sync)
    with pytest.raises(OSError, match="synchronization failed"):
        fetch_archives([ARCHIVE], tmp_path, open_url=lambda *_a, **_kw: BytesIO(CONTENT))
    assert target.read_bytes() == b"earlier incomplete download"
    assert list(tmp_path.iterdir()) == [target]
