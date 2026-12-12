"""CLI for assembling, retrieving and publishing an already verified candidate."""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import re
import shutil
import stat
import subprocess
import sys
import zipfile
from pathlib import Path

if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts.release import publication_contract
from scripts.release.publication_client import MAX_PACKAGE, read_client_source, verify_client_producer
from scripts.release.publication_contract import (
    CHECKSUM_NAME,
    MANIFEST_NAME,
    SCHEMA,
    SOURCE_ROOT,
    PublicationError,
    assemble,
    canonical_digest,
    canonical_json,
    command_diagnostic,
    file_identity,
    parse_object,
    read_object,
    require,
    verify_inventory,
    verify_manifest,
    verify_origin,
)
from scripts.release.publication_http import GitHub, env_seconds
from scripts.release.publication_platform import fetch_platform
from scripts.release.publication_session import (
    ReleaseSession,
    candidate_jobs,
    validate_receipt_path,
    verify_candidate_jobs,
    verify_provenance,
)


def artifact_digest(api: GitHub, artifact_id: int) -> str:
    """Read the platform digest of an explicit immutable artifact ID, never search runs."""

    require(artifact_id > 0, "positive artifact ID required")
    metadata = api.get(f"/repos/{api.repository}/actions/artifacts/{artifact_id}")
    require(metadata.get("id") == artifact_id and metadata.get("expired") is False, "artifact unavailable")
    digest = metadata.get("digest")
    require(isinstance(digest, str), "artifact digest missing")
    return canonical_digest(digest)


def regular_member(entry: zipfile.ZipInfo) -> bool:
    return (
        entry.filename == entry.orig_filename
        and not entry.is_dir()
        and stat.S_IFMT(entry.external_attr >> 16) in (0, stat.S_IFREG)
        and not entry.flag_bits & 1
    )


def verify_production_input(api: GitHub, args: argparse.Namespace, producer: dict[str, object]) -> dict[str, object]:
    """Check the producer's unique ZIP member against the supplied staging file before assembly."""
    from scripts.release.publication_client import check_producer

    origin = {"runId": args.run_id, "runAttempt": args.attempt}
    check_producer(producer, origin)
    frozen = read_client_source(args.source, args.commit)
    jobs = candidate_jobs(api, run_id=args.run_id, attempt=args.attempt, commit=args.commit)
    manifest = {
        "origin": origin,
        "schema": SCHEMA,
        "repository": args.repository,
        "sourceCommit": args.commit,
        "client": {"producer": producer},
    }
    verify_client_producer(api, manifest, jobs)
    prefix = f"/repos/{args.repository}/actions"
    run = api.get(f"{prefix}/runs/{args.run_id}/attempts/{args.attempt}")
    require(
        run.get("event") == "workflow_dispatch"
        and args.source_ref in {f"refs/heads/{run.get('head_branch')}", f"refs/tags/{run.get('head_branch')}"},
        "client producer ref mismatch",
    )
    result = subprocess.run(
        ["gh", "api", f"{prefix}/artifacts/{args.client_artifact_id}/zip"], capture_output=True, timeout=120
    )
    require(
        result.returncode == 0 and f"sha256:{hashlib.sha256(result.stdout).hexdigest()}" == args.client_artifact_digest,
        "client build ZIP digest mismatch",
    )
    name = frozen["client"]["asset"]
    with zipfile.ZipFile(io.BytesIO(result.stdout)) as bundle:
        require(bundle.namelist() == [name], "client ZIP inventory mismatch")
        entry = bundle.getinfo(name)
        require(regular_member(entry) and 0 < entry.file_size <= MAX_PACKAGE, "invalid client ZIP member")
        return {"bytes": entry.file_size, "sha256": hashlib.sha256(bundle.read(entry)).hexdigest()}


def check_publication_claim(
    api: GitHub, *, candidate: int, progress: int | None, claim_id: int | None, run_id: int, attempt: int
) -> None:
    """The serialized workflow consumes each predecessor exactly once, including the initial dispatch."""
    require(attempt == 1 and run_id > 0, "publication requires a new workflow dispatch")
    name = f"docwen-publish-claim-{candidate}-{progress or 0}"
    result = api.get(f"/repos/{api.repository}/actions/artifacts?name={name}&per_page=2")
    records = result.get("artifacts")
    require(isinstance(records, list) and result.get("total_count") == len(records), "ambiguous publication claims")
    if claim_id is None:
        require(not records, "publication input already consumed; resume from the latest progress")
        return
    require(len(records) == 1 and claim_id > 0, "missing or duplicate publication claim")
    claim = records[0]
    require(
        claim.get("id") == claim_id
        and claim.get("name") == name
        and claim.get("expired") is False
        and claim.get("workflow_run", {}).get("id") == run_id,
        "publication claim does not belong to this run",
    )


def restore_progress(
    api: GitHub, *, artifact_id: int, digest: str, receipt: Path, commit: str, expected: dict[str, object] | None = None
) -> bytes:
    prefix = f"/repos/{api.repository}"
    metadata = api.get(f"{prefix}/actions/artifacts/{artifact_id}")
    require(
        metadata.get("id") == artifact_id and metadata.get("expired") is False and metadata.get("digest") == digest,
        "progress artifact identity mismatch",
    )
    match = re.fullmatch(r"docwen-publication-progress-([1-9]\d*)-([1-9]\d*)", metadata.get("name", ""))
    require(match is not None, "unexpected progress artifact name")
    assert match is not None
    run_id, attempt = map(int, match.groups())
    require(metadata.get("workflow_run", {}).get("id") == run_id, "progress artifact belongs to another run")
    run = api.get(f"{prefix}/actions/runs/{run_id}/attempts/{attempt}")
    require(
        run.get("status") == "completed"
        and run.get("head_sha") == commit
        and run.get("path") == ".github/workflows/release.yml",
        "progress owner is active or has different source",
    )
    try:
        response = subprocess.run(
            ["gh", "api", f"{prefix}/actions/artifacts/{artifact_id}/zip"], capture_output=True, timeout=60
        )
    except subprocess.TimeoutExpired as error:
        raise PublicationError(
            command_diagnostic(f"progress artifact download timed out: {artifact_id}", "timeout", error.stderr)
        ) from None
    require(
        response.returncode == 0,
        command_diagnostic(f"progress artifact download failed: {artifact_id}", response.returncode, response.stderr),
    )

    require(f"sha256:{hashlib.sha256(response.stdout).hexdigest()}" == digest, "progress archive digest mismatch")
    with zipfile.ZipFile(io.BytesIO(response.stdout)) as archive:
        require(archive.namelist() == ["publication-progress.json"], "progress ZIP inventory mismatch")
        require(archive.getinfo("publication-progress.json").file_size <= 65536, "progress receipt exceeds limit")
        require(regular_member(archive.getinfo("publication-progress.json")), "invalid progress ZIP member")
        state = parse_object(archive.read("publication-progress.json"))
    if expected is not None:
        require(
            run.get("id") == run_id
            and run.get("run_attempt") == attempt
            and run.get("repository", {}).get("full_name") == api.repository,
            "progress owner mismatch",
        )
        require(
            all(state.get(key) == value and type(state.get(key)) is type(value) for key, value in expected.items()),
            "progress candidate identity mismatch",
        )
    require(state.get("sourceCommit") == commit, "progress receipt source mismatch")
    content = canonical_json(state)
    require(not receipt.is_symlink(), "progress receipt must not be a link")
    if receipt.exists():
        require(receipt.read_bytes() == content, "existing progress receipt differs")
    else:
        with receipt.open("xb") as stream:
            stream.write(content)
    return content


def release_notes(path: Path, version: str) -> str:
    text = path.read_text(encoding="utf-8")
    sections = re.split(r"(?m)^## ", text)
    matches = [section for section in sections[1:] if re.match(rf"{re.escape(version)}(?:\s|$)", section)]
    require(len(matches) == 1, "exact version release notes missing or duplicated")
    return "## " + matches[0].strip()


def fetch_candidate(
    api: GitHub,
    *,
    output: Path,
    artifact_id: int,
    digest: str,
    repository: str,
    version: str,
    commit: str,
    source: Path = SOURCE_ROOT,
    explicit_digest: bool = True,
) -> None:
    require(not output.exists() and output.parent.is_dir(), "candidate output must be new inside an owned directory")
    metadata = api.get(f"/repos/{repository}/actions/artifacts/{artifact_id}")
    require(
        metadata.get("id") == artifact_id and metadata.get("digest") == digest and metadata.get("expired") is False,
        "artifact identity mismatch",
    )
    output.mkdir()
    archive = output / "download.zip"
    with archive.open("xb") as stream:
        try:
            result = subprocess.run(
                ["gh", "api", f"/repos/{repository}/actions/artifacts/{artifact_id}/zip"],
                stdout=stream,
                stderr=subprocess.PIPE,
                timeout=env_seconds("DOCWEN_PUBLICATION_ARTIFACT_TIMEOUT", 600),
            )
        except subprocess.TimeoutExpired as error:
            raise PublicationError(
                command_diagnostic(f"candidate artifact download timed out: {artifact_id}", "timeout", error.stderr)
            ) from None
    require(
        result.returncode == 0,
        command_diagnostic(f"candidate artifact download failed: {artifact_id}", result.returncode, result.stderr),
    )
    require(f"sha256:{file_identity(archive)['sha256']}" == digest, "downloaded artifact digest mismatch")
    with zipfile.ZipFile(archive) as bundle:
        entries = bundle.infolist()
        metadata_entries = [item for item in entries if item.filename == MANIFEST_NAME]
        require(
            len(metadata_entries) == 1
            and regular_member(metadata_entries[0])
            and metadata_entries[0].file_size <= 1024**2,
            "invalid candidate metadata",
        )
        bound = parse_object(bundle.read(metadata_entries[0]))
        verify_manifest(bound, repository=repository, version=version, commit=commit, source=source)
        require(explicit_digest or bound["schema"] != SCHEMA, "explicit candidate digest required")
        expected = set(bound["assets"]) | {MANIFEST_NAME, CHECKSUM_NAME}
        require(
            len(entries) == len(expected) and {entry.filename for entry in entries} == expected,
            "artifact ZIP inventory mismatch",
        )
        require(
            all(
                regular_member(entry)
                and entry.file_size
                <= (
                    1024**2
                    if entry.filename in (MANIFEST_NAME, CHECKSUM_NAME)
                    else bound["assets"][entry.filename]["bytes"]
                )
                for entry in entries
            ),
            "unexpected artifact member",
        )
        for entry in entries:
            with bundle.open(entry) as member, (output / entry.filename).open("xb") as target:
                shutil.copyfileobj(member, target)
    archive.unlink()
    manifest = verify_inventory(output, repository=repository, version=version, commit=commit, source=source)
    origin = manifest["origin"]
    run = api.get(f"/repos/{repository}/actions/runs/{origin['runId']}/attempts/{origin['runAttempt']}")
    verify_origin(manifest, run, metadata, digest=digest)
    jobs = candidate_jobs(api, run_id=origin["runId"], attempt=origin["runAttempt"], commit=commit)
    verify_candidate_jobs(jobs)
    verify_client_producer(api, manifest, jobs)
    if manifest["schema"] == SCHEMA:
        verify_provenance(output, manifest, tuple(sorted(expected)))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    subparsers = parser.add_subparsers(dest="operation", required=True)
    for operation in ("assemble", "fetch", "fetch-platform", "inspect", "publish", "verify"):
        command = subparsers.add_parser(operation)
        command.add_argument("--repository", required=True)
        command.add_argument("--version", required=True)
        command.add_argument("--commit", required=True)
        command.add_argument("--directory", type=Path, required=True)
        if operation == "assemble":
            command.add_argument("--builds", type=Path, required=True)
            command.add_argument("--source", type=Path, required=True)
            command.add_argument("--run-id", type=int, required=True)
            command.add_argument("--attempt", type=int, required=True)
            command.add_argument("--source-ref", required=True)
            command.add_argument("--windows-manifest", type=Path)
            command.add_argument("--client-artifact-id", type=int)
            command.add_argument("--client-artifact-digest", type=canonical_digest)
            command.add_argument("--client-attempt", type=int)
        else:
            command.add_argument("--artifact-id", type=int, required=True)
            command.add_argument("--artifact-digest", type=canonical_digest)
        if operation in {"fetch-platform", "inspect", "publish", "verify"}:
            command.add_argument("--receipt", type=Path, required=True)
        if operation == "fetch-platform":
            command.add_argument("--platform", choices=("windows", "linux", "macos"), required=True)
            command.add_argument("--source", type=Path, default=SOURCE_ROOT)
        if operation in {"publish", "verify"}:
            command.add_argument("--acceptance-artifact-id", type=int)
            command.add_argument("--acceptance-artifact-digest", type=canonical_digest)
            command.add_argument(
                "--notes", type=Path, required=operation == "publish", default=SOURCE_ROOT / "CHANGELOG.md"
            )
        if operation == "verify":
            command.add_argument("--publication-binding")
        if operation == "publish":
            command.add_argument("--run-id", type=int)
            command.add_argument("--attempt", type=int)
            command.add_argument("--claim-id", type=int)
            command.add_argument("--prepare-only", action="store_true")
            command.add_argument("--prepared", type=Path)
            command.add_argument("--resume-artifact-id", type=int)
            command.add_argument("--resume-artifact-digest", type=canonical_digest)
    args = parser.parse_args(argv)
    try:
        api = None
        if args.operation == "publish":
            require(
                args.artifact_id > 0
                and args.artifact_digest is not None
                and args.acceptance_artifact_id is not None
                and args.acceptance_artifact_id > 0
                and args.acceptance_artifact_id != args.artifact_id
                and args.acceptance_artifact_digest is not None,
                "publish requires explicit candidate and acceptance IDs and digests",
            )
            require(
                (args.resume_artifact_id is None) == (args.resume_artifact_digest is None)
                and (args.resume_artifact_id is None or args.resume_artifact_id > 0),
                "resume requires explicit progress ID and digest",
            )
        if args.operation != "assemble":
            api = GitHub(args.repository)
            explicit_digest = args.artifact_digest is not None
            if args.operation != "publish" and not explicit_digest:
                args.artifact_digest = artifact_digest(api, args.artifact_id)
        if args.operation == "assemble":
            producer = None
            producer_asset = None
            if any(
                value is not None
                for value in (args.client_artifact_id, args.client_artifact_digest, args.client_attempt)
            ):
                producer = {
                    "runId": args.run_id,
                    "runAttempt": args.client_attempt,
                    "artifactId": args.client_artifact_id,
                    "artifactDigest": args.client_artifact_digest,
                }
                producer_asset = verify_production_input(GitHub(args.repository), args, producer)
            assemble(
                args.builds,
                args.directory,
                client_producer=producer,
                producer_asset=producer_asset,
                repo=args.repository,
                version=args.version,
                commit=args.commit,
                run_id=args.run_id,
                attempt=args.attempt,
                source=args.source,
                source_ref=args.source_ref,
                windows_manifest=args.windows_manifest,
            )
        elif args.operation == "fetch-platform":
            assert api is not None
            selected_fetch = fetch_platform
            metadata = api.get(f"/repos/{args.repository}/actions/artifacts/{args.artifact_id}")
            producer = bool(re.fullmatch(r"docwen-windows-[1-9]\d*-[1-9]\d*", metadata.get("name", "")))
            if producer:
                from scripts.release.windows_candidate import fetch as fetch_windows

                require(args.platform == "windows", "Windows producer cannot supply another platform")
                require(explicit_digest, "Windows producer requires an explicit artifact digest")
                selected_fetch = fetch_windows
            result = selected_fetch(
                api,
                output=args.directory,
                receipt=args.receipt,
                artifact_id=args.artifact_id,
                digest=args.artifact_digest,
                repository=args.repository,
                version=args.version,
                commit=args.commit,
                **(
                    {}
                    if producer
                    else {"platform": args.platform, "source": args.source, "explicit_digest": explicit_digest}
                ),
            )
            print(json.dumps(result, ensure_ascii=False))
        elif args.operation == "fetch":
            assert api is not None
            fetch_candidate(
                api,
                source=publication_contract.SOURCE_ROOT,
                output=args.directory,
                artifact_id=args.artifact_id,
                digest=args.artifact_digest,
                repository=args.repository,
                version=args.version,
                commit=args.commit,
                explicit_digest=explicit_digest,
            )
        else:
            assert api is not None
            v3 = read_object(args.directory / MANIFEST_NAME).get("schema") == SCHEMA
            require(not v3 or explicit_digest, "explicit candidate digest required")
            require(args.operation != "publish" or v3, "historical candidates are read-only")
            if args.operation == "verify" and not v3:
                require(
                    args.acceptance_artifact_id is None and args.acceptance_artifact_digest is None,
                    "historical candidates have no acceptance binding",
                )
            validate_receipt_path(args.directory, args.receipt)
            if args.operation == "publish":
                require(
                    args.run_id and args.attempt and args.prepare_only == (args.claim_id is None),
                    "publication requires workflow and claim identity",
                )
                check_publication_claim(
                    api,
                    candidate=args.artifact_id,
                    progress=args.resume_artifact_id,
                    claim_id=args.claim_id,
                    run_id=args.run_id,
                    attempt=args.attempt,
                )
            restored_progress = None
            if args.operation == "publish" and args.prepared is not None:
                validate_receipt_path(args.directory, args.prepared)
                require(
                    not args.prepare_only
                    and args.prepared.resolve() != args.receipt.resolve()
                    and args.receipt.samefile(args.prepared),
                    "publication checkpoint must originate from this preflight",
                )
                # Recovery still independently downloads and compares the predecessor below.
                restored_progress = args.receipt.read_bytes()
            if args.operation == "publish" and args.resume_artifact_id is not None:
                restored_progress = restore_progress(
                    api,
                    artifact_id=args.resume_artifact_id,
                    digest=args.resume_artifact_digest,
                    receipt=args.receipt,
                    commit=args.commit,
                    expected={
                        "schema": "docwen-publication-progress-v1",
                        "repository": args.repository,
                        "version": args.version,
                        "artifactId": args.artifact_id,
                        "artifactDigest": args.artifact_digest,
                        "acceptanceArtifactId": args.acceptance_artifact_id,
                        "acceptanceArtifactDigest": args.acceptance_artifact_digest,
                        "manifestSha256": file_identity(args.directory / MANIFEST_NAME)["sha256"],
                    },
                )
            session = ReleaseSession(
                api,
                args.directory,
                args.receipt,
                repository=args.repository,
                version=args.version,
                commit=args.commit,
                artifact_id=args.artifact_id,
                artifact_digest=args.artifact_digest,
                acceptance_artifact_id=getattr(args, "acceptance_artifact_id", None),
                acceptance_artifact_digest=getattr(args, "acceptance_artifact_digest", None),
                restored_progress=restored_progress,
            )
            if v3 and args.operation in {"publish", "verify"}:
                source_url = f"https://github.com/{args.repository}/blob/{args.commit}/SOURCE_CODE.txt"
                notes = release_notes(args.notes, args.version)
                notes += f"\n\n[Corresponding source and build instructions / 对应源码与构建说明]({source_url})"
                session.expected_notes = notes
            if args.operation == "publish":
                assert session.expected_notes is not None
                if args.prepare_only:
                    session.prepare_publication(preserve_checkpoint=restored_progress is not None)
                    result = session.state
                else:
                    result = session.publish(notes=session.expected_notes)
            else:
                session.verify_source()
                session.verify_provenance()
                session.save(provenance="verified")
                if args.operation == "inspect":
                    session.save(stage="candidate-verified", origin=session.manifest["origin"], assets=session.assets)
                    result = session.state
                else:
                    if args.publication_binding is not None:
                        session.bind_readback(args.publication_binding)
                    release = session.load_release(wait=True)
                    session.save(releaseId=release["id"])
                    result = session.verify_published()
            print(json.dumps(result, ensure_ascii=False))
    except (PublicationError, OSError, ValueError, zipfile.BadZipFile, subprocess.SubprocessError) as error:
        print(f"publication failed: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
