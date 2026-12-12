"""Draft, upload, publish, and independent readback of one exact candidate."""

from __future__ import annotations

import hashlib
import http.client
import json
import os
import re
import secrets
import subprocess
import sys
import time
from pathlib import Path
from typing import Any
from urllib.parse import quote

from scripts.release import publication_contract
from scripts.release.publication_acceptance import verify_acceptance
from scripts.release.publication_client import verify_client_producer
from scripts.release.publication_contract import (
    MANIFEST_NAME,
    SCHEMA,
    WORKFLOW,
    PublicationError,
    canonical_digest,
    canonical_json,
    command_diagnostic,
    file_identity,
    parse_object,
    publication_assets,
    require,
    verify_inventory,
    verify_origin,
)
from scripts.release.publication_http import ApiError, GitHub, PendingRead, env_seconds, read_with_retry


def read_budget() -> float:
    """Recovery budget for one logical read; slow transports raise it explicitly."""

    return env_seconds("DOCWEN_PUBLICATION_READ_BUDGET", 60)


def data_timeout() -> float:
    """Wall-clock ceiling for one asset upload; slow transports raise it explicitly."""

    return env_seconds("DOCWEN_PUBLICATION_DATA_TIMEOUT", 600)


def verify_candidate_jobs(payload: dict[str, Any]) -> None:
    jobs = payload.get("jobs", [])
    require(payload.get("total_count") == len(jobs), "incomplete candidate job response")
    expected = {
        "source-checks",
        "Tests on windows-latest",
        "Tests on ubuntu-24.04",
        "Tests on macos-15",
        "Required checks",
        "Source identity",
        "Build Windows packages",
        "Build Linux packages",
        "Build macOS packages",
        "verify-release",
    }
    for name in expected:
        matching = [job for job in jobs if job.get("name", "").split(" / ")[-1] == name]
        require(
            len(matching) == 1 and matching[0].get("conclusion") == "success",
            f"required candidate job did not pass: {name}",
        )


def candidate_jobs(api: GitHub, *, run_id: int, attempt: int, commit: str) -> dict[str, Any]:
    """Resolve rerun dependencies within this exact run, never from another build.

    GitHub may omit unchanged successful jobs or copy them with new job IDs. The
    most recent occurrence wins, including failures and skips; an older success
    must never mask a failed replacement. Bound the history and reject gaps.
    """
    require(0 < attempt <= 20, "candidate attempt history exceeds limit")
    selected: dict[str, dict[str, Any]] = {}
    for number in range(attempt, 0, -1):
        prefix = f"/repos/{api.repository}/actions/runs/{run_id}/attempts/{number}"
        run = api.get(prefix)
        require(
            run.get("id") == run_id
            and run.get("run_attempt") == number
            and run.get("head_sha") == commit
            and run.get("path") == WORKFLOW
            and run.get("repository", {}).get("full_name") == api.repository
            and run.get("event") in {"push", "workflow_dispatch"},
            "candidate attempt source mismatch",
        )
        payload = api.get(prefix + "/jobs?per_page=100")
        jobs = payload.get("jobs", [])
        require(payload.get("total_count") == len(jobs), "incomplete candidate job response")
        names: set[str] = set()
        for job in jobs:
            name = job.get("name", "").split(" / ")[-1]
            require(name not in names, "ambiguous candidate job")
            names.add(name)
            require(
                job.get("run_id", run_id) == run_id and job.get("run_attempt", number) == number,
                "candidate job run mismatch",
            )
            if name not in selected:
                selected[name] = {**job, "run_attempt": number, "producer_attempt": number}
            else:
                latest = selected[name]
                # Carried jobs retain their execution timestamps and steps even
                # when GitHub assigns a new ID and run_attempt. Only identical,
                # complete successful executions can identify an older producer.
                if (
                    latest.get("conclusion") == job.get("conclusion") == "success"
                    and latest.get("started_at")
                    and latest.get("completed_at")
                    and latest.get("steps")
                    and all(latest.get(key) == job.get(key) for key in ("started_at", "completed_at", "steps"))
                ):
                    latest["producer_attempt"] = number
    return {"total_count": len(selected), "jobs": list(selected.values())}


def verify_provenance(directory: Path, manifest: dict[str, Any], names: tuple[str, ...]) -> None:
    """Check provenance for the bytes actually being consumed."""
    for name in names:
        try:
            result = subprocess.run(
                [
                    "gh",
                    "attestation",
                    "verify",
                    str(directory / name),
                    "--repo",
                    manifest["repository"],
                    "--signer-workflow",
                    f"{manifest['repository']}/{WORKFLOW}",
                    "--source-digest",
                    manifest["sourceCommit"],
                    "--source-ref",
                    manifest["origin"]["sourceRef"],
                    "--deny-self-hosted-runners",
                ],
                capture_output=True,
                text=True,
                timeout=60,
            )
        except subprocess.TimeoutExpired as error:
            raise PublicationError(
                command_diagnostic(f"build provenance verification timed out: {name}", "timeout", error.stderr)
            ) from None
        require(
            result.returncode == 0,
            command_diagnostic(f"build provenance verification failed: {name}", result.returncode, result.stderr),
        )


def validate_receipt_path(directory: Path, receipt: Path) -> None:
    require(receipt.parent.is_dir() and not receipt.is_symlink(), "receipt must be in an existing owned directory")
    require(not receipt.resolve().is_relative_to(directory.resolve()), "receipt must be outside candidate inventory")


class ReleaseSession:
    def __init__(
        self,
        api: GitHub,
        directory: Path,
        receipt: Path,
        *,
        repository: str,
        version: str,
        commit: str,
        artifact_id: int,
        artifact_digest: str,
        acceptance_artifact_id: int | None = None,
        acceptance_artifact_digest: str | None = None,
        restored_progress: bytes | None = None,
    ) -> None:
        self.api = api
        self.directory = directory
        self.receipt = receipt
        self.repository, self.version, self.commit = repository, version, commit
        self.prefix = f"/repos/{repository}"
        self._admitted = False
        self.expected_notes: str | None = None
        self._observed_creation: str | None = None
        self._observed_binding: str | None = None
        self.manifest = verify_inventory(
            directory, repository=repository, version=version, commit=commit, source=publication_contract.SOURCE_ROOT
        )
        self.assets = publication_assets(directory, self.manifest)
        self.identity = {
            "schema": "docwen-publication-progress-v1",
            "repository": repository,
            "version": version,
            "sourceCommit": commit,
            "manifestSha256": file_identity(directory / MANIFEST_NAME)["sha256"],
            "artifactId": artifact_id,
            "artifactDigest": artifact_digest,
        }
        if acceptance_artifact_id is not None or acceptance_artifact_digest is not None:
            require(
                type(acceptance_artifact_id) is int
                and acceptance_artifact_id > 0
                and acceptance_artifact_id != artifact_id
                and isinstance(acceptance_artifact_digest, str)
                and acceptance_artifact_digest != artifact_digest
                and canonical_digest(acceptance_artifact_digest) == acceptance_artifact_digest,
                "invalid acceptance identity",
            )
            self.identity.update(
                acceptanceArtifactId=acceptance_artifact_id, acceptanceArtifactDigest=acceptance_artifact_digest
            )
        validate_receipt_path(directory, receipt)
        self._checkpoint = restored_progress
        if restored_progress is None:
            require(not receipt.exists(), "publication receipt already exists, explicit recovery required")
            self.state = {**self.identity, "stage": "prepared", "pending": None}
        else:
            require(receipt.read_bytes() == restored_progress, "restored progress changed")
            self.state = parse_object(restored_progress)
            require(
                self.state.get("stage")
                in ("prepared", "tag-confirmed", "draft-created", "draft-verified", "published-awaiting-readback"),
                "terminal or unknown receipt cannot be resumed",
            )
        require(
            all(
                self.state.get(key) == value and type(self.state.get(key)) is type(value)
                for key, value in self.identity.items()
            ),
            "publication receipt identity mismatch",
        )

    def save(self, **fields: Any) -> None:
        require(self.state["stage"] not in {"verified", "candidate-verified"}, "terminal receipt cannot change")
        updated = {**self.state, **fields}
        content = canonical_json(updated)
        replacement = self.receipt.with_suffix(".next")
        require(
            replacement != self.receipt and not replacement.exists(), "publication receipt replacement already exists"
        )
        with replacement.open("xb") as stream:
            stream.write(content)
            stream.flush()
            os.fsync(stream.fileno())
        if self._checkpoint is None:
            try:
                os.link(replacement, self.receipt)
            finally:
                replacement.unlink()
        else:
            require(
                not self.receipt.is_symlink() and self.receipt.read_bytes() == self._checkpoint,
                "publication receipt changed during session",
            )
            replacement.replace(self.receipt)
        self.state = updated
        self._checkpoint = content

    def verify_source(self) -> None:
        origin = self.manifest["origin"]
        run = self.api.get(f"{self.prefix}/actions/runs/{origin['runId']}/attempts/{origin['runAttempt']}")
        artifact = self.api.get(f"{self.prefix}/actions/artifacts/{self.identity['artifactId']}")
        require(artifact.get("id") == self.identity["artifactId"], "artifact ID mismatch")
        verify_origin(self.manifest, run, artifact, digest=self.identity["artifactDigest"])
        jobs = candidate_jobs(self.api, run_id=origin["runId"], attempt=origin["runAttempt"], commit=self.commit)
        verify_candidate_jobs(jobs)
        verify_client_producer(self.api, self.manifest, jobs)

    def verify_accepted_source(self) -> dict[str, str]:
        """Keep the verified candidate through either an ancestry-preserving or squash merge."""

        repository = self.api.get(self.prefix)
        branch = repository.get("default_branch")
        require(isinstance(branch, str) and bool(branch), "default branch missing")
        head = self.api.get(f"{self.prefix}/commits/{quote(branch, safe='')}")
        head_sha = head.get("sha")
        require(isinstance(head_sha, str) and len(head_sha) == 40, "default branch commit missing")
        accepted = head_sha == self.commit
        basis = "exact-commit"
        if not accepted:
            comparison = self.api.get(f"{self.prefix}/compare/{self.commit}...{head_sha}")
            source = comparison.get("base_commit", {})
            require(source.get("sha") == self.commit, "source comparison mismatch")
            if (
                comparison.get("status") == "ahead"
                and comparison.get("merge_base_commit", {}).get("sha") == self.commit
            ):
                accepted, basis = True, "ancestor"
            else:
                tree = source.get("commit", {}).get("tree", {}).get("sha")
                accepted = (
                    isinstance(tree, str)
                    and len(tree) == 40
                    and tree == head.get("commit", {}).get("tree", {}).get("sha")
                )
                basis = "identical-tree"
        require(accepted, "candidate source has not been accepted by the default branch")
        return {"defaultBranch": branch, "commit": head_sha, "basis": basis}

    def verify_tag(self, *, wait: bool = False) -> None:
        record = read_with_retry(
            lambda timeout: self.api.request(
                "GET", f"{self.prefix}/git/ref/tags/{quote(self.version, safe='')}", timeout=timeout
            ),
            budget=read_budget(),
            allow_missing=wait,
        )
        target = record.get("object", {})
        for _ in range(4):
            if target.get("type") == "commit":
                require(target.get("sha") == self.commit, "release tag source mismatch")
                return
            require(target.get("type") == "tag", "release tag is not a commit")
            target = self.api.get(f"{self.prefix}/git/tags/{target['sha']}").get("object", {})
        raise PublicationError("release tag nesting exceeds limit")

    def ensure_tag(self) -> None:
        require(self._admitted, "publication requires native acceptance")
        try:
            self.verify_tag(wait=self.state.get("pending") == "create-tag")
        except ApiError as error:
            if error.status != 404:
                raise
            require(
                self.manifest["origin"]["sourceRef"].startswith("refs/heads/"),
                "the candidate's original tag is missing",
            )
            self.write_once(
                "create-tag",
                "POST",
                f"{self.prefix}/git/refs",
                body={"ref": f"refs/tags/{self.version}", "sha": self.commit},
            )
            self.verify_tag(wait=True)
        if self.state.get("pending") == "create-tag":
            self.save(pending=None, stage="tag-confirmed")

    def verify_provenance(self) -> None:
        verify_provenance(self.directory, self.manifest, (*self.assets, MANIFEST_NAME))

    def validate_release(self, release: dict[str, Any]) -> None:
        require(type(release.get("id")) is int and release["id"] > 0, "release ID missing")
        require(
            release.get("tag_name") == self.version and release.get("prerelease") is False, "release identity mismatch"
        )
        known_id = self.state.get("releaseId")
        require(known_id is None or release["id"] == known_id, "release ID changed")
        require(type(release.get("draft")) is bool, "release state missing")
        if self.manifest["schema"] == SCHEMA:
            body = release["body"] if isinstance(release.get("body"), str) else ""
            marker = re.search(
                r"^<!-- docwen-candidate:([0-9a-f]{64}) acceptance:([1-9][0-9]*):(sha256:[0-9a-f]{64}) "
                r"creation:([0-9a-f]{32}) -->(?=\r?$)",
                body,
                re.MULTILINE,
            )
            if not marker or body.count("docwen-candidate:") != 1 or marker[1] != self.identity["manifestSha256"]:
                raise PublicationError("release binding missing, ambiguous or belongs to another candidate")
            require(
                marker[2] != str(self.identity["artifactId"]) and marker[3] != self.identity["artifactDigest"],
                "invalid acceptance identity",
            )
            if "acceptanceArtifactId" in self.identity:
                require(
                    marker[2] == str(self.identity["acceptanceArtifactId"])
                    and marker[3] == self.identity["acceptanceArtifactDigest"],
                    "release acceptance changed",
                )
            if release["draft"] or self.state.get("pending") == "create-draft" or "draftCreationId" in self.state:
                require(
                    self.state.get("draftCreationId") == marker[4],
                    "draft creation ID differs from original publication progress",
                )
            require(self._observed_binding in (None, marker[0]), "release binding changed during readback")
            if self.expected_notes is not None:
                expected = f"{self.expected_notes.rstrip()}\n\n{marker[0]}"
                require(release.get("name") == self.version, "release title changed")
                require(body.replace("\r\n", "\n") == expected.replace("\r\n", "\n"), "release notes changed")
            self._observed_creation = marker[4]
            self._observed_binding = marker[0]
            # GitHub ignores target_commitish for existing tags. verify_tag checks the actual Git object.
        if release["draft"]:
            require(
                self._admitted and (known_id is not None or self.state.get("pending") == "create-draft"),
                "existing draft requires its original publication progress",
            )

    def binding(self) -> str:
        if self.manifest["schema"] == SCHEMA:
            require("acceptanceArtifactId" in self.identity, "draft requires its original acceptance identity")
            return (
                f"<!-- docwen-candidate:{self.identity['manifestSha256']} "
                f"acceptance:{self.identity['acceptanceArtifactId']}:{self.identity['acceptanceArtifactDigest']} "
                f"creation:{self.state['draftCreationId']} -->"
            )
        return f"<!-- docwen-candidate:{self.identity['manifestSha256']} -->"

    def find_draft(self, deadline: float) -> dict[str, Any] | None:
        """The tag endpoint omits drafts. Discover a unique ID under the publishing token."""

        def get(path: str) -> Any:
            remaining = deadline - time.monotonic()
            require(remaining > 0, "draft lookup budget exhausted")
            return self.api.request("GET", path, timeout=remaining)

        match = None
        for page in range(1, 101):
            path = f"{self.prefix}/releases?per_page=100&page={page}"
            releases = get(path)
            require(isinstance(releases, list) and len(releases) <= 100, "invalid release list")
            for record in releases:
                require(isinstance(record, dict) and isinstance(record.get("tag_name"), str), "invalid release record")
                if record["tag_name"] == self.version:
                    require(match is None, "ambiguous release for candidate tag")
                    self.validate_release(record)
                    match = record
            if len(releases) < 100:
                break
        else:
            raise PublicationError("release listing exceeds recovery limit")
        if match is None:
            return None
        release = get(f"{self.prefix}/releases/{match['id']}")
        self.validate_release(release)
        require(release["id"] == match["id"], "release ID changed")
        return release

    def load_release(self, *, wait: bool = False) -> dict[str, Any]:
        release_id = self.state.get("releaseId")
        suffix = str(release_id) if release_id else f"tags/{quote(self.version, safe='')}"

        def read(timeout: float) -> dict[str, Any]:
            deadline = time.monotonic() + timeout
            try:
                result = self.api.request("GET", f"{self.prefix}/releases/{suffix}", timeout=timeout)
            except ApiError as error:
                if error.status != 404 or release_id is not None or not self._admitted:
                    raise
                try:
                    existing = self.find_draft(deadline)
                except ApiError as lookup:
                    if lookup.status == 404:
                        raise PendingRead("release listing or draft unavailable") from lookup
                    raise
                if existing is None:
                    raise
                return existing
            self.validate_release(result)
            return result

        return read_with_retry(read, budget=read_budget(), allow_missing=wait)

    def write_once(
        self, operation: str, method: str, path: str, *, body: object = None, data: bytes | None = None
    ) -> None:
        require(self._admitted, "publication requires native acceptance")
        pending = self.state.get("pending")
        require(pending in (None, operation), "another publication write requires reconciliation")
        if pending is not None:
            return  # The caller must resolve the previous remote outcome by reading.
        if operation == "create-draft":
            assert isinstance(body, dict)
            # Persist ownership together with the write intent, even if the request never reaches GitHub.
            self.save(pending=operation, draftCreationId=secrets.token_hex(16))
            body = {**body, "body": f"{body['body']}\n\n{self.binding()}"}
        else:
            self.save(pending=operation)
        try:
            result = self.api.request(
                method, path, timeout=data_timeout() if data is not None else 60, body=body, data=data
            )
            if operation == "create-draft":
                self.validate_release(result)
                require(result["draft"] is True, "draft creation returned a published release")
                self.save(releaseId=result["id"], stage="draft-created", pending=None)
            elif operation == "publish":
                self.validate_release(result)
                require(result.get("draft") is False, "publish response still describes a draft")
                self.save(stage="published-awaiting-readback", pending=None)
        except ApiError as error:
            explicitly_rejected = error.status == 429 or (error.status == 403 and error.limited)
            if explicitly_rejected:
                # GitHub returned a rate-limit rejection before accepting the
                # write. Clear the pending marker so a later invocation can
                # retry from the same receipt once the limit has lifted.
                self.save(pending=None)
                raise
            # A rejected create (including a tag conflict) cannot confer ownership of an existing draft.
            if not error.transient and (operation == "create-draft" or error.status != 422):
                self.save(pending=None)
                raise
            # Unknown write outcomes are never automatically repeated,
            # including after a timeout, 5xx response, or lost response.
        except (TimeoutError, OSError, http.client.HTTPException, json.JSONDecodeError):
            pass

    def remote_assets(self, release: dict[str, Any], *, complete: bool) -> dict[str, dict[str, Any]]:
        records = release.get("assets")
        if not isinstance(records, list):
            raise PendingRead("release assets are not visible yet")
        result: dict[str, dict[str, Any]] = {}
        for asset in records:
            name = asset.get("name")
            require(name in self.assets and name not in result, "unexpected or duplicate remote asset")
            if asset.get("state") != "uploaded" or not asset.get("digest"):
                raise PendingRead("asset upload is not visible yet")
            expected = self.assets[name]
            require(
                asset.get("size") == expected["bytes"] and asset.get("digest") == f"sha256:{expected['sha256']}",
                f"remote asset mismatch: {name}",
            )
            require(type(asset.get("id")) is int and asset["id"] > 0, "asset ID missing")
            result[name] = asset
        require(len({entry["id"] for entry in result.values()}) == len(result), "duplicate release asset ID")
        if complete and set(result) != set(self.assets):
            raise PendingRead("release inventory is not complete yet")
        return result

    def observe(self, *, published: bool, complete: bool) -> tuple[dict[str, Any], dict[str, Any]]:
        release_id = self.state["releaseId"]

        def read(timeout: float):
            release = self.api.request("GET", f"{self.prefix}/releases/{release_id}", timeout=timeout)
            self.validate_release(release)
            if published and (
                release.get("draft") is not False
                or release.get("immutable") is not True
                or not release.get("published_at")
            ):
                raise PendingRead("immutable published state is not visible yet")
            if not published:
                require(release.get("draft") is True, "draft was published before verification completed")
            return release, self.remote_assets(release, complete=complete)

        return read_with_retry(read, budget=read_budget(), allow_missing=True)

    def prepare_publication(self, *, preserve_checkpoint: bool = False) -> None:
        require(self.manifest["schema"] == SCHEMA, "historical candidates are read-only")
        require(
            type(self.identity["artifactId"]) is int
            and self.identity["artifactId"] > 0
            and canonical_digest(self.identity["artifactDigest"]) == self.identity["artifactDigest"]
            and "acceptanceArtifactId" in self.identity,
            "publication requires frozen candidate and acceptance identities",
        )
        checked = verify_inventory(
            self.directory,
            repository=self.repository,
            version=self.version,
            commit=self.commit,
            source=publication_contract.SOURCE_ROOT,
        )
        require(
            checked == self.manifest
            and file_identity(self.directory / MANIFEST_NAME)["sha256"] == self.identity["manifestSha256"]
            and publication_assets(self.directory, checked) == self.assets,
            "candidate changed before publication",
        )
        self.verify_source()
        self.verify_provenance()
        subject = verify_acceptance(self.api, self.manifest, self.identity, source=publication_contract.SOURCE_ROOT)
        require(self.state.get("acceptanceSha256", subject) == subject, "original acceptance changed")
        accepted = self.verify_accepted_source()
        # A resume preflight must leave the predecessor byte-identical even if main advanced.
        # The claimed dispatch rechecks admission and records the live head before writing.
        if not preserve_checkpoint:
            self.save(provenance="verified", acceptanceSha256=subject, acceptedSource=accepted)

    def publish(self, *, notes: str) -> dict[str, Any]:
        self.prepare_publication()
        self._admitted = True
        try:
            return self._publish_accepted(notes=notes)
        finally:
            self._admitted = False

    def _publish_accepted(self, *, notes: str) -> dict[str, Any]:
        require(self._admitted, "publication requires native acceptance")
        self.expected_notes = notes
        try:
            release = self.load_release(wait=self.state.get("pending") == "create-draft")
        except ApiError as error:
            if error.status != 404 or self.state.get("releaseId") is not None:
                raise
            release = None
        if release is not None and release.get("draft") is False:
            self.save(releaseId=release["id"])
            return self.confirm_published()
        self.ensure_tag()
        if release is None:
            self.write_once(
                "create-draft",
                "POST",
                f"{self.prefix}/releases",
                body={
                    "tag_name": self.version,
                    "target_commitish": self.commit,
                    "name": self.version,
                    "body": notes.rstrip(),
                    "draft": True,
                    "prerelease": False,
                },
            )
            release = self.load_release(wait=True)
        self.save(releaseId=release["id"])
        if self.state.get("pending") == "create-draft":
            self.save(pending=None, stage="draft-created")
        self.validate_release(release)
        for name in self.assets:
            release, remote = self.observe(published=False, complete=False)
            operation = f"upload:{name}"
            if name not in remote:
                require(file_identity(self.directory / name) == self.assets[name], f"local asset changed: {name}")
                content = (self.directory / name).read_bytes()
                require(
                    len(content) == self.assets[name]["bytes"]
                    and hashlib.sha256(content).hexdigest() == self.assets[name]["sha256"],
                    f"upload bytes changed: {name}",
                )
                self.write_once(
                    operation,
                    "POST",
                    f"{self.prefix}/releases/{release['id']}/assets?name={quote(name, safe='')}",
                    data=content,
                )

                def read_asset(timeout: float, name=name, release_id=release["id"]):
                    observed = self.api.request("GET", f"{self.prefix}/releases/{release_id}", timeout=timeout)
                    self.validate_release(observed)
                    assets = self.remote_assets(observed, complete=False)
                    if name not in assets:
                        raise PendingRead("uploaded asset is not visible yet")
                    return assets[name]

                read_with_retry(read_asset, budget=read_budget(), allow_missing=True)
            if self.state.get("pending") == operation:
                self.save(pending=None)
        # The independent verification job downloads the immutable hosted bytes.
        # Here the platform's complete draft inventory, sizes and digests gate publication.
        self.observe(published=False, complete=True)
        self.save(stage="draft-verified")
        self.verify_tag()
        self.write_once(
            "publish",
            "PATCH",
            f"{self.prefix}/releases/{self.state['releaseId']}",
            body={"draft": False, "make_latest": "true"},
        )
        return self.confirm_published()

    def bind_readback(self, binding: str) -> None:
        """Pin both identities from the publishing job before looking at GitHub."""
        match = re.fullmatch(r"([1-9][0-9]*):([0-9a-f]{32}):(created|observed)", binding)
        if not match or self.manifest["schema"] != SCHEMA or "acceptanceArtifactId" not in self.identity:
            raise PublicationError("invalid publication readback binding")
        self.save(releaseId=int(match[1]), draftCreationId=match[2], creationBasis=match[3])

    def _creation_evidence(self) -> dict[str, str]:
        if self.manifest["schema"] != SCHEMA:
            return {}
        if self._observed_creation is None:
            raise PublicationError("missing observed release creation ID")
        basis = "created" if "draftCreationId" in self.state else "observed"
        return {"draftCreationId": self._observed_creation, "creationBasis": self.state.get("creationBasis", basis)}

    def confirm_published(self) -> dict[str, Any]:
        """Confirm immutable state without duplicating the independent byte readback."""

        self.verify_tag()
        release, assets = self.observe(published=True, complete=True)
        self.save(
            stage="published-awaiting-readback",
            pending=None,
            releaseUrl=release.get("html_url"),
            **self._creation_evidence(),
            assets={name: {"id": record["id"], **self.assets[name]} for name, record in assets.items()},
        )
        return self.state

    def verify_published(self) -> dict[str, Any]:
        self.verify_tag()
        release, assets = self.observe(published=True, complete=True)
        self.save(stage="published-awaiting-readback", pending=None)
        verified_ids = {name: asset["id"] for name, asset in assets.items()}
        self.verify_remote_bytes(assets)
        self.verify_tag()
        # GitHub still allows release metadata edits while the assets are immutable.
        release, assets = self.observe(published=True, complete=True)
        require(
            verified_ids == {name: asset["id"] for name, asset in assets.items()},
            "release asset IDs changed during readback",
        )
        self.save(
            stage="verified",
            downloadAccess="anonymous",
            releaseUrl=release.get("html_url"),
            **self._creation_evidence(),
            assets={name: {"id": record["id"], **self.assets[name]} for name, record in assets.items()},
        )
        from tools.workspace_cleanup import plan_published_candidate

        try:
            closeout = plan_published_candidate(
                self.directory,
                self.receipt,
                expected_artifact_id=self.identity["artifactId"],
                expected_artifact_digest=self.identity["artifactDigest"],
            )
        except (OSError, ValueError, PublicationError) as error:
            # HousekeepingError derives from ValueError. Readback already succeeded.
            print(f"Publication verified; cleanup blocked, candidate retained: {error}", file=sys.stderr)
            return self.state
        if closeout is not None:
            print(f"Publication verified; candidate cleanup plan: {closeout}", file=sys.stderr)
        return self.state

    def verify_remote_bytes(self, assets: dict[str, Any]) -> None:
        for name in assets:
            path = f"/{self.repository}/releases/download/{self.version}/{quote(name, safe='')}"
            observed = read_with_retry(
                lambda timeout, path=path, size=self.assets[name]["bytes"]: self.api.download_identity(
                    path, timeout=timeout, size=size
                ),
                budget=data_timeout(),
                allow_missing=True,
            )
            require(observed == self.assets[name], f"remote bytes mismatch: {name}")
