"""Synthetic v3 production, full recovery, selected platforms and fail-closed cases."""

from __future__ import annotations

import hashlib
import io
import subprocess
import tarfile
import zipfile
from pathlib import Path

import pytest
from scripts.release import (
    publication,
    publication_download,
    publication_platform,
)
from scripts.release import (
    publication_client as client,
)
from scripts.release import (
    publication_contract as contract,
)
from scripts.release.publication_contract import PublicationError, canonical_json
from tests.support.publication import COMMIT, REPOSITORY, VERSION, FakeGitHub, candidate
from tests.test_repo.test_publication_platform import PlatformGitHub

pytestmark = pytest.mark.contract
IDENTITY = {"repository": REPOSITORY, "commit": COMMIT, "version": VERSION}
ASSET = "zhyx91-docwen-machine-client-0.1.0.tgz"


def pack(files, *, fault=""):
    output = io.BytesIO()
    with tarfile.open(fileobj=output, mode="w:gz") as archive:
        for name, data in files.items():
            entry = tarfile.TarInfo(name)
            entry.size = len(data)
            if fault == "link":
                entry.type = tarfile.SYMTYPE
                entry.linkname = "package/dist/index.js"
            archive.addfile(entry, io.BytesIO(data))
            if fault == "duplicate":
                archive.addfile(entry, io.BytesIO(data))
    return output.getvalue()


def zip_bytes(files):
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, content in files.items():
            archive.writestr(name, content)
    return buffer.getvalue()


def digest(content):
    return "sha256:" + hashlib.sha256(content).hexdigest()


@pytest.fixture
def prepared(tmp_path: Path, monkeypatch):
    candidate(tmp_path)
    source = tmp_path / "source"
    package = source / client.CLIENT_ROOT
    package.mkdir(parents=True)
    root = {"name": client.CLIENT_NAME, "version": "0.1.0", "license": "MIT"}
    manifest = {
        **root,
        "type": "module",
        "volta": {"node": "24.23.0"},
        "packageManager": "npm@11.17.0",
        "exports": {".": {"types": "./dist/index.d.ts", "import": "./dist/index.js"}},
    }
    (package / "package.json").write_bytes(canonical_json(manifest))
    (package / "package-lock.json").write_bytes(canonical_json({**root, "packages": {"": root}}))
    (package / "README.md").write_bytes(b"usage")
    (package / "LICENSE").write_bytes(b"MIT license")
    (package / "tsconfig.json").write_bytes(b"{}")
    (package / "src").mkdir()
    files = {name: (package / name.removeprefix("package/")).read_bytes() for name in client.METADATA}
    for module in ("index", "frames"):
        (package / "src" / (module + ".ts")).write_bytes(b"export {};")
        for suffix in (".js", ".d.ts"):
            files["package/dist/" + module + suffix] = b"export {};"
    conformance = {"contract_set": "docwen.contracts.v1"}
    for group in ("schemas", "fixtures"):
        name = group + "/one.json"
        (source / "contracts" / group).mkdir(parents=True)
        (source / "contracts" / name).write_bytes(b"{}")
        conformance[group] = [{"path": name}]
    (source / client.CONFORMANCE).write_bytes(canonical_json(conformance))
    listing = []
    for path in source.rglob("*"):
        if path.is_file():
            raw = path.read_bytes()
            oid = hashlib.sha1(f"blob {len(raw)}\0".encode() + raw, usedforsecurity=False).hexdigest()
            listing.append(f"100644 blob {oid}\t{path.relative_to(source).as_posix()}\0")

    def git(root, *args):
        assert root == source
        if args[0] == "rev-parse":
            assert args[-1] == COMMIT + "^{commit}^{tree}"
            return b"a" * 40
        assert args[0] == "ls-tree"
        return "".join(listing).encode()

    monkeypatch.setattr(client, "_git", git)
    builds = tmp_path / "builds"
    (builds / "client").mkdir()
    payload = pack(files)
    (builds / "client" / ASSET).write_bytes(payload)
    producer = {"artifactId": 30, "artifactDigest": digest(zip_bytes({ASSET: payload})), "runId": 10, "runAttempt": 1}
    options = {
        "repo": REPOSITORY,
        "version": VERSION,
        "commit": COMMIT,
        "source_ref": f"refs/tags/{VERSION}",
        "source": source,
        "run_id": 10,
        "attempt": 1,
        "client_producer": producer,
        "producer_asset": contract.file_identity(builds / "client" / ASSET),
    }
    return source, builds, tmp_path / "v3", options, files


@pytest.fixture
def assembled(prepared):
    source, builds, output, options, _ = prepared
    manifest = contract.assemble(builds, output, **options)
    return source, output, manifest


def test_complete_client_candidate(assembled):
    source, output, manifest = assembled
    assert contract.verify_inventory(output, source=source, **IDENTITY) == manifest
    assert manifest["schema"] == "docwen-publication-candidate-v3"
    assert len(manifest["sourceInputs"]) == 7 and len(manifest["assets"]) == 6
    assert set(manifest["assets"]) == set(contract.package_names(VERSION)) | {ASSET}
    assert len(contract.publication_assets(output, manifest)) == 7
    assert len(list(output.iterdir())) == 8
    assert len((output / "SHA256SUMS.txt").read_text().splitlines()) == 6
    assert manifest["client"]["asset"] == ASSET
    assert len(manifest["client"]["files"]) == 7


@pytest.mark.parametrize(
    "fault", ["none", "owner", "artifactId", "artifactDigest", "manifestSha256", "repository", "version"]
)
def test_progress_requires_original_v3_candidate_and_completed_owner(tmp_path, monkeypatch, fault):
    api = FakeGitHub()
    expected = {
        "schema": "docwen-publication-progress-v1",
        "repository": REPOSITORY,
        "version": VERSION,
        "artifactId": 20,
        "artifactDigest": api.artifact["digest"],
        "manifestSha256": "e" * 64,
    }
    state = {**expected, "sourceCommit": COMMIT, "pending": "publish"}
    if fault == "owner":
        api.run["run_attempt"] = 2
    elif fault != "none":
        state[fault] = "replacement"
    archive = zip_bytes({"publication-progress.json": canonical_json(state)})
    api.artifact.update(id=50, name="docwen-publication-progress-10-1", digest=digest(archive))
    monkeypatch.setattr(
        publication.subprocess, "run", lambda *a, **kw: subprocess.CompletedProcess(a, 0, stdout=archive)
    )
    receipt = tmp_path / "progress.json"
    args = {"artifact_id": 50, "digest": digest(archive), "receipt": receipt, "commit": COMMIT, "expected": expected}
    if fault == "none":
        publication.restore_progress(api, **args)
        assert contract.read_object(receipt) == state
    else:
        with pytest.raises(PublicationError):
            publication.restore_progress(api, **args)
        assert not receipt.exists()
    assert not api.writes


@pytest.mark.parametrize(
    "fault",
    ["duplicate", "link", "extra", "missing", "traversal", "unmatched", "changed", "trailer", "producer", "legacy"],
)
def test_bad_production_never_exposes_output(prepared, fault):
    _, builds, output, options, files = prepared
    if fault == "extra":
        files.update({"package/dist/extra.js": b"a", "package/dist/extra.d.ts": b"b"})
    if fault == "missing":
        del files["package/dist/index.js"]
    if fault == "traversal":
        files["package/../outside"] = b"a"
    if fault == "unmatched":
        del files["package/dist/frames.d.ts"]
    if fault == "changed":
        files["package/LICENSE"] = b"other"
    if fault == "producer":
        options["client_producer"]["runId"] = 5
    if fault == "legacy":
        options.pop("client_producer")
    (builds / "client" / ASSET).write_bytes(pack(files, fault=fault) + (b"extra" if fault == "trailer" else b""))
    options["producer_asset"] = contract.file_identity(builds / "client" / ASSET)
    with pytest.raises(PublicationError):
        contract.assemble(builds, output, **options)
    assert not output.exists()


@pytest.mark.parametrize(
    "name",
    [
        *client.NATIVE_INPUTS,
        *client.CLIENT_INPUTS,
        "contracts/fixtures/one.json",
        "contracts/schemas/one.json",
        client.CLIENT_ROOT + "/src/index.ts",
    ],
)
def test_input_must_still_match_selected_source(assembled, name):
    source, output, _ = assembled
    (source / name).write_bytes(b"changed")
    with pytest.raises(PublicationError, match="differs from commit"):
        contract.verify_inventory(output, source=source, **IDENTITY)


@pytest.mark.parametrize(
    "fault", ["digest", "boolean", "field", "schema", "checksum", "client", "integrity", "asset", "duplicate"]
)
def test_reject_manifest_or_archive_drift(assembled, fault):
    source, output, manifest = assembled
    item = manifest["client"]
    if fault == "digest":
        item["files"]["package/dist/index.js"]["sha256"] = "1" * 64
    if fault == "boolean":
        item["producer"]["runAttempt"] = True
    if fault == "field":
        item["extra"] = "x"
    if fault == "schema":
        manifest["schema"] = contract.LEGACY_SCHEMA
    if fault == "checksum":
        (output / contract.CHECKSUM_NAME).write_bytes(b"wrong")
    if fault == "client":
        item["version"] = VERSION
    if fault == "integrity":
        item["integrity"] = "sha512-" + "A" * 86 + "=="
    if fault == "asset":
        (output / ASSET).write_bytes(b"changed")
    data = canonical_json(manifest)
    if fault == "duplicate":
        data = b'{"client": {},' + data[1:]
    (output / contract.MANIFEST_NAME).write_bytes(data)
    with pytest.raises(PublicationError):
        contract.verify_inventory(output, source=source, **IDENTITY)


class ClientGitHub(PlatformGitHub):
    def __init__(self, directory, manifest):
        super().__init__(directory)
        self.jobs["total_count"] += 1
        self.jobs["jobs"].append({"name": client.CLIENT_JOB, "conclusion": "success"})
        self.producer = {
            "id": 30,
            "name": "docwen-client-10-1",
            "expired": False,
            "workflow_run": {"id": 10, "head_sha": COMMIT},
            "digest": manifest["client"]["producer"]["artifactDigest"],
        }
        self.archives[20] = zip_bytes({p.name: p.read_bytes() for p in directory.iterdir()})
        self.artifact["digest"] = digest(self.archives[20])

    def get(self, path, *, allow_missing=False):
        if path.endswith("/artifacts/30"):
            return self.producer
        return super().get(path, allow_missing=allow_missing)


@pytest.mark.parametrize(
    "mode", ["windows", "linux", "macos", "full", "wrong-run", "expired", "job", "extra", "digest", "provenance"]
)
def test_retrieval_checks_producer_and_never_extracts_client_for_native_platform(
    assembled, monkeypatch, tmp_path, mode
):
    source, output, manifest = assembled
    api = ClientGitHub(output, manifest)
    monkeypatch.setattr(publication.subprocess, "run", api.execute)
    monkeypatch.setattr(publication_download, "open_response", api.open_response)
    monkeypatch.setattr(publication_platform, "download_artifact", publication_download.download_artifact_in_process)
    if mode == "wrong-run":
        api.producer["workflow_run"]["id"] = 9
    if mode == "expired":
        api.producer["expired"] = True
    if mode == "job":
        api.jobs["jobs"][-1]["conclusion"] = "failure"
    if mode == "extra":
        api.archives[20] = zip_bytes({**{p.name: p.read_bytes() for p in output.iterdir()}, "unlisted": b"x"})
        api.artifact["digest"] = digest(api.archives[20])
    if mode == "provenance":
        api.fail_provenance = True
    dest = tmp_path / "retrieved"
    args = dict(
        **IDENTITY,
        source=source,
        output=dest,
        artifact_id=20,
        digest=api.artifact["digest"],
        explicit_digest=mode != "digest",
    )
    if mode in ("windows", "linux", "macos"):
        receipt = publication_platform.fetch_platform(api, platform=mode, receipt=tmp_path / "receipt.json", **args)
        assert len(receipt["assets"]) == (1 if mode == "windows" else 2)
        assert not (dest / ASSET).exists() and "20" not in api.downloads and "30" not in api.downloads
        assert set(api.provenance) == {contract.MANIFEST_NAME, contract.CHECKSUM_NAME, *receipt["assets"]}
    elif mode == "full":
        publication.fetch_candidate(api, **args)
        assert set(api.provenance) == {p.name for p in output.iterdir()}
        assert contract.verify_inventory(dest, source=source, **IDENTITY) == manifest
    else:
        with pytest.raises(PublicationError):
            publication.fetch_candidate(api, **args)
    assert not api.writes


@pytest.mark.parametrize("fault", ["none", "digest", "extra", "bytes", "identity", "attempt"])
def test_production_cli_checks_independent_zip_before_assembly(assembled, monkeypatch, tmp_path, fault):
    source, output, manifest = assembled
    api = ClientGitHub(output, manifest)
    files = {ASSET: (output / ASSET).read_bytes()}
    if fault == "extra":
        files["other"] = b"extra"
    if fault == "bytes":
        files[ASSET] += b"replacement"
    zip_data = zip_bytes(files)
    api.producer["digest"] = digest(zip_data)
    if fault == "identity":
        api.producer["name"] = "docwen-client-10-2"

    def run(args, **kwargs):
        assert args == ["gh", "api", f"/repos/{REPOSITORY}/actions/artifacts/30/zip"]
        return subprocess.CompletedProcess(args, 0, stdout=zip_data + (b"extra" if fault == "digest" else b""))

    monkeypatch.setattr(publication, "GitHub", lambda _: api)
    monkeypatch.setattr(publication.subprocess, "run", run)
    dest = tmp_path / "from-cli"
    result = publication.main(
        [
            "assemble",
            "--repository",
            REPOSITORY,
            "--commit",
            COMMIT,
            "--version",
            VERSION,
            "--directory",
            str(dest),
            "--source",
            str(source),
            "--builds",
            str(tmp_path / "builds"),
            "--run-id",
            "10",
            "--attempt",
            "1",
            "--source-ref",
            f"refs/tags/{VERSION}",
            "--client-artifact-id",
            "30",
            "--client-artifact-digest",
            api.producer["digest"],
            "--client-attempt",
            "2" if fault == "attempt" else "1",
        ]
    )
    if fault == "none":
        assert result == 0
        assert contract.verify_inventory(dest, source=source, **IDENTITY)["assets"] == manifest["assets"]
    else:
        assert result == 1 and not dest.exists()
    assert not api.writes
