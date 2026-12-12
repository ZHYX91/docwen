"""MSIX publication, path ownership and interruption recovery."""

from __future__ import annotations

import json
import os
import subprocess
from pathlib import Path
from types import SimpleNamespace

import pytest
from scripts.release import build_msix
from scripts.release.publication_contract import file_identity

pytestmark = pytest.mark.contract

_REPO_ROOT = Path(__file__).resolve().parents[2]
_CONFIG_PATH = _REPO_ROOT / "release" / "windows-store-msix.v1.json"


@pytest.mark.parametrize("fault", ["partial_copy", "hash_mismatch", "metadata_link", "foreign_output", "success"])
def test_msix_publication_owns_partial_files_until_package_and_metadata_commit(tmp_path, monkeypatch, fault):
    """Real files/lease/publication; the SDK build is explicitly not executed here."""
    import hashlib
    import shutil

    output = tmp_path / "output" / "DocWen.msix"
    metadata_path = tmp_path / "output" / "DocWen.json"
    work = tmp_path / "work"
    original_bytes = b"PK\x03\x04already-verified-msix-from-one-build"
    digest = hashlib.sha256(original_bytes).hexdigest()
    build_calls = []

    def finished_build(**kwargs):
        build_calls.append(kwargs["work"].root)
        (kwargs["work"].root / "built.msix").write_bytes(original_bytes)
        return {"bytes": len(original_bytes), "sha256": digest, "assetName": output.name}

    monkeypatch.setattr(build_msix, "_build_msix", finished_build)
    copy_file = shutil.copyfileobj
    link = os.link

    def failing_copy(source, target):
        if fault == "partial_copy":
            target.write(source.read(7))
            raise OSError("injected partial MSIX copy")
        copy_file(source, target)
        if fault == "hash_mismatch":
            target.write(b"wrong trailing bytes")

    def publication_link(source, target, **kwargs):
        if Path(target) == metadata_path and fault == "metadata_link":
            raise OSError("injected metadata commit failure")
        if Path(target) == output and fault == "foreign_output":
            output.write_bytes(b"foreign publication")
        return link(source, target, **kwargs)

    monkeypatch.setattr(shutil, "copyfileobj", failing_copy)
    monkeypatch.setattr(os, "link", publication_link)
    options = {
        "payload_root": tmp_path / "payload",
        "output": output,
        "work_root": work,
        "config": {},
        "makeappx": tmp_path / "makeappx.exe",
        "metadata_output": metadata_path,
        "packaging_commit": "a" * 40,
    }
    if fault == "success":
        metadata = build_msix.build_msix(**options)
        assert output.read_bytes() == original_bytes
        assert json.loads(metadata_path.read_text()) == metadata
        assert metadata["packagingCommit"] == "a" * 40
        assert not work.exists()
        assert not list(output.parent.glob(".docwen-msix-publish-*"))
    else:
        with pytest.raises((OSError, build_msix.MsixBuildError)):
            build_msix.build_msix(**options)
        assert (work / "built.msix").read_bytes() == original_bytes
        lease = json.loads((work / ".docwen-temp-lease.json").read_text())
        assert lease["state"] == "retained-failure"
        publications = list(output.parent.glob(".docwen-msix-publish-*"))
        assert len(publications) == 1
        publication = publications[0]
        assert json.loads((publication / ".docwen-temp-lease.json").read_text())["state"] == "retained-failure"
        recovery = json.loads((publication / "publication.json").read_text())
        assert recovery["package"] == {"path": str(output), "bytes": len(original_bytes), "sha256": digest}
        assert recovery["metadata"]["path"] == str(metadata_path)
        assert recovery["metadata"]["content"]["packagingCommit"] == "a" * 40
        assert not metadata_path.exists()
        if fault == "metadata_link":
            assert output.read_bytes() == original_bytes
            assert hashlib.sha256(output.read_bytes()).hexdigest() == recovery["package"]["sha256"]
        elif fault == "foreign_output":
            assert output.read_bytes() == b"foreign publication"
        else:
            assert not output.exists()
            staged = (publication / output.name).read_bytes()
            assert staged == (
                original_bytes[:7] if fault == "partial_copy" else original_bytes + b"wrong trailing bytes"
            )
    assert build_calls == [work]


@pytest.mark.parametrize("existing", ["package", "metadata"])
def test_msix_publication_refuses_unknown_preexisting_bytes(tmp_path, existing):
    import hashlib

    built = tmp_path / "built.msix"
    built.write_bytes(b"verified package")
    output = tmp_path / "final.msix"
    metadata_path = tmp_path / "final.json"
    foreign = output if existing == "package" else metadata_path
    foreign.write_bytes(b"unknown owner bytes")
    with pytest.raises(build_msix.MsixBuildError, match="must_be_new"):
        build_msix._publish_msix(
            built=built,
            output=output,
            metadata_output=metadata_path,
            metadata={"bytes": len(built.read_bytes()), "sha256": hashlib.sha256(built.read_bytes()).hexdigest()},
        )
    assert foreign.read_bytes() == b"unknown owner bytes"
    assert not list(tmp_path.glob(".docwen-msix-publish-*"))


def test_msix_requested_metadata_cannot_be_discarded_with_build_work(tmp_path):
    work = tmp_path / "work"
    with pytest.raises(build_msix.MsixBuildError, match="metadata_must_be_outside_work"):
        build_msix.build_msix(
            payload_root=tmp_path / "payload",
            output=tmp_path / "final.msix",
            work_root=work,
            config={},
            makeappx=tmp_path / "makeappx.exe",
            metadata_output=work / "receipt.json",
        )
    assert not work.exists()


@pytest.mark.parametrize("phase", ["build-error", "before-publication", "after-publication"])
@pytest.mark.parametrize("change", ["root", "marker", "content", "hardlink"])
def test_msix_work_rejects_replacement_even_with_the_same_lease(tmp_path, monkeypatch, phase, change):
    work = tmp_path / "work"
    marker = work / ".docwen-temp-lease.json"
    output = tmp_path / "final.msix"
    original = tmp_path / "original"
    publish = build_msix._publish_msix
    expected = {}

    def replace_work():
        content = marker.read_bytes()
        if change == "root":
            work.rename(original)
            work.mkdir()
            # Even moving the original marker cannot authorize a new root.
            (original / marker.name).rename(marker)
        elif change == "marker":
            marker.rename(original)
            marker.write_bytes(content)
        elif change == "content":
            marker.write_bytes(content + b" ")
        else:
            os.link(marker, original)
        expected["marker"] = marker.read_bytes()
        (work / "foreign").write_bytes(b"new owner")

    def build(**kwargs):
        built = work / "built.msix"
        built.write_bytes(b"verified")
        result = file_identity(built)
        if phase != "after-publication":
            replace_work()
        if phase == "build-error":
            raise OSError("original build error")
        return result

    def publish_and_replace(**kwargs):
        publish(**kwargs)
        replace_work()

    monkeypatch.setattr(build_msix, "_build_msix", build)
    monkeypatch.setattr(build_msix, "_publish_msix", publish_and_replace)
    error = OSError if phase == "build-error" else (build_msix.MsixBuildError, ValueError)
    with pytest.raises(error, match="original build error" if phase == "build-error" else "changed"):
        build_msix.build_msix(
            payload_root=tmp_path / "payload",
            output=output,
            work_root=work,
            config={},
            makeappx=tmp_path / "unused.exe",
        )
    assert marker.read_bytes() == expected["marker"]
    assert (work / "foreign").read_bytes() == b"new owner"
    recovery = json.loads((tmp_path / "work.recovery.json").read_bytes())
    if phase == "after-publication":
        assert output.read_bytes() == b"verified"
        assert recovery["knownOutcome"] == "completed-success"
    else:
        assert not output.exists()
        assert recovery["knownOutcome"] == "retained-failure"


@pytest.mark.parametrize("replace_marker", [False, True])
def test_msix_partial_cleanup_preserves_publication_and_recovers_only_missing_marker(
    tmp_path, monkeypatch, replace_marker
):
    work = tmp_path / "work"
    marker = work / ".docwen-temp-lease.json"
    output = tmp_path / "final.msix"
    receipt = tmp_path / "final.json"
    remove = build_msix.shutil.rmtree

    def build(**kwargs):
        built = work / "built.msix"
        built.write_bytes(b"verified")
        return file_identity(built)

    def partial_cleanup(root, **kwargs):
        if root != work:
            return remove(root, **kwargs)
        marker.unlink()
        if replace_marker:
            marker.write_bytes(b"another owner's lease")
        raise PermissionError("injected cleanup failure")

    monkeypatch.setattr(build_msix, "_build_msix", build)
    monkeypatch.setattr(build_msix.shutil, "rmtree", partial_cleanup)
    with pytest.raises(PermissionError, match="injected cleanup failure"):
        build_msix.build_msix(
            payload_root=tmp_path / "payload",
            output=output,
            metadata_output=receipt,
            work_root=work,
            config={},
            makeappx=tmp_path / "unused.exe",
        )
    assert output.read_bytes() == b"verified"
    assert json.loads(receipt.read_bytes()) == file_identity(output)
    if replace_marker:
        assert marker.read_bytes() == b"another owner's lease"
        recovery = json.loads((tmp_path / "work.recovery.json").read_bytes())
        assert recovery["knownOutcome"] == "completed-success"
    else:
        lease = json.loads(marker.read_bytes())
        assert lease["state"] == "retained-cleanup-failure"
        assert lease["outcome"] == "completed-success"


def test_msix_resource_index_does_not_unlink_another_runs_list(tmp_path, monkeypatch):
    lease = build_msix._create_work_root(tmp_path / "work")
    staging = lease.root / "staging"
    staging.mkdir()
    makepri = tmp_path / "makepri.exe"
    makepri.touch()
    resource_list = staging / "docwen-shell.resfiles"

    def simulate_sdk(args, **kwargs):
        if args[1] == "createconfig":
            (lease.root / "priconfig.xml").write_bytes(b"<config><index/></config>")
        else:
            assert args[1] == "new"
            lease.root.rename(tmp_path / "original")
            staging.mkdir(parents=True)
            lease.marker.write_bytes(lease.marker_content)
            resource_list.write_bytes(b"another run")
        return subprocess.CompletedProcess(args, 0)

    monkeypatch.setattr(build_msix, "subprocess", SimpleNamespace(run=simulate_sdk))
    with pytest.raises(ValueError, match="identity_changed"):
        build_msix.write_resource_index(staging, lease, makepri)
    assert resource_list.read_bytes() == b"another run"


@pytest.mark.parametrize("asset", ["../escape.msix", r"..\escape.msix", "nested/package.msix", "C:package.msix"])
def test_msix_output_root_requires_a_single_asset_name(tmp_path, asset):
    config = json.loads(_CONFIG_PATH.read_bytes())
    config["assetName"] = asset
    path = tmp_path / "config.json"
    path.write_text(json.dumps(config))
    with pytest.raises(build_msix.MsixBuildError, match="msix_config_asset_name"):
        build_msix.read_config(path)


@pytest.mark.parametrize("target", ["package", "receipt", "parent"])
def test_msix_build_rejects_redirected_destinations_before_packaging(tmp_path, monkeypatch, target):
    parent = tmp_path / "output"
    output = parent / "candidate.msix"
    receipt = parent / "metadata.json"
    foreign = tmp_path / "other"
    if target != "parent":
        parent.mkdir()
    else:
        foreign.mkdir()
    link = {"package": output, "receipt": receipt, "parent": parent}[target]
    try:
        link.symlink_to(foreign, target_is_directory=target == "parent")
    except OSError as error:
        if getattr(error, "winerror", None) == 1314:
            pytest.skip("Windows symlink privilege unavailable")
        raise

    def unexpected(**kwargs):
        pytest.fail("redirected destination admitted")

    monkeypatch.setattr(build_msix, "_build_msix", unexpected)
    with pytest.raises(build_msix.MsixBuildError, match="must_be_new"):
        build_msix.build_msix(
            payload_root=tmp_path / "payload",
            output=output,
            work_root=tmp_path / "work",
            config={},
            makeappx=tmp_path / "unused.exe",
            metadata_output=receipt,
        )
    assert link.is_symlink()
    assert not list(foreign.iterdir()) if target == "parent" else not foreign.exists()


@pytest.mark.parametrize("target", ["package", "receipt"])
@pytest.mark.parametrize("phase", ["build", "publication"])
def test_msix_build_rechecks_output_parents_before_publication(tmp_path, monkeypatch, target, phase):
    output = tmp_path / "packages" / "candidate.msix"
    receipt = tmp_path / "records" / "metadata.json"
    parent = output.parent if target == "package" else receipt.parent
    parent.mkdir()

    def build(**kwargs):
        built = kwargs["work"].root / "built.msix"
        built.write_bytes(b"verified")
        if phase == "build":
            replace_parent()
        return file_identity(built)

    def replace_parent():
        parent.rename(tmp_path / "original")
        parent.mkdir()

    publish = build_msix._publish_msix

    def publish_after_swap(**kwargs):
        if phase == "publication":
            replace_parent()
        publish(**kwargs)

    monkeypatch.setattr(build_msix, "_publish_msix", publish_after_swap)
    monkeypatch.setattr(build_msix, "_build_msix", build)
    with pytest.raises(build_msix.MsixBuildError, match="must_be_new"):
        build_msix.build_msix(
            payload_root=tmp_path / "payload",
            output=output,
            work_root=tmp_path / "work",
            config={},
            makeappx=tmp_path / "unused.exe",
            metadata_output=receipt,
        )
    assert not output.exists() and not receipt.exists()
    assert not list(parent.iterdir())
