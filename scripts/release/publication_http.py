"""Bounded read recovery; write outcomes are reconciled without repeating writes."""

from __future__ import annotations

import http.client
import json
import math
import os
import re
import subprocess
import tempfile
import time
import urllib.error
import urllib.request
from collections.abc import Callable
from contextlib import suppress
from datetime import UTC, datetime
from email.utils import parsedate_to_datetime
from typing import Any

from scripts.release.publication_contract import PublicationError, command_diagnostic, require


class PendingRead(PublicationError):
    def __init__(self, message: str, *, retry_after: float = 0) -> None:
        super().__init__(message)
        self.retry_after = retry_after


class ApiError(PublicationError):
    def __init__(self, status: int, *, retry_after: float = 0, limited: bool = False, diagnostic: str = "") -> None:
        super().__init__(f"GitHub request failed: HTTP {status}" + (f"; {diagnostic}" if diagnostic else ""))
        self.status = status
        self.retry_after = retry_after
        self.limited = limited
        self.transient = status in {408, 429, 500, 502, 503, 504} or (status == 403 and limited)


def retry_after_seconds(value: str | None) -> float:
    if not value:
        return 0
    try:
        return max(0, float(value))
    except ValueError:
        try:
            return max(0, (parsedate_to_datetime(value) - datetime.now(UTC)).total_seconds())
        except (TypeError, ValueError):
            return 0


def env_seconds(name: str, default: float, *, minimum: float = 1.0) -> float:
    """Read a transfer budget override from the environment.

    Each caller supplies its own default; slow transports can override finite
    budgets explicitly instead of monkey-patching this module.
    """

    value = os.environ.get(name)
    if not value:
        return default
    try:
        seconds = float(value)
    except ValueError as error:
        raise PublicationError(f"{name} must be a number of seconds") from error
    if not math.isfinite(seconds) or seconds < minimum:
        raise PublicationError(f"{name} must be at least {minimum:g} seconds")
    return seconds


def read_with_retry[T](
    operation: Callable[[float], T],
    *,
    budget: float = 60,
    clock: Callable[[], float] = time.monotonic,
    sleep: Callable[[float], None] = time.sleep,
    allow_missing: bool = False,
) -> T:
    deadline = clock() + budget
    attempt = 0
    while True:
        remaining = deadline - clock()
        if remaining <= 0:
            raise PublicationError("read recovery budget exhausted")
        try:
            result = operation(remaining)
            if clock() > deadline:
                raise PublicationError("read recovery budget exhausted during request")
            return result
        except (PendingRead, ApiError, TimeoutError, OSError, http.client.HTTPException, json.JSONDecodeError) as error:
            if isinstance(error, ApiError) and not (error.transient or (allow_missing and error.status == 404)):
                raise
            remaining = deadline - clock()
            delay = max(min(2 ** (attempt + 1), 16), getattr(error, "retry_after", 0))
            if delay >= remaining:
                raise PublicationError(
                    "read recovery budget exhausted; "
                    + command_diagnostic("last read failure", type(error).__name__, str(error))
                ) from error
            sleep(delay)
            attempt += 1


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        # JSON endpoints never require redirecting the bearer token.
        raise PublicationError("unexpected authenticated API redirect")


class _ArtifactRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


class GitHub:
    def __init__(self, repository: str) -> None:
        self.repository = repository
        token = os.environ.get("GH_TOKEN") or os.environ.get("GITHUB_TOKEN")
        if not token:
            result = subprocess.run(["gh", "auth", "token"], check=True, capture_output=True, text=True, timeout=30)
            token = result.stdout.strip()
        if not token:
            raise PublicationError("GitHub authentication unavailable")
        self._token = token
        self._opener = urllib.request.build_opener(_NoRedirect())
        self._not_before = 0.0

    def request(self, method: str, path: str, *, timeout: float, body: object = None, data: bytes | None = None) -> Any:
        remaining_limit = self._not_before - time.monotonic()
        if remaining_limit > 0:
            raise PendingRead("waiting for GitHub rate limit", retry_after=remaining_limit)
        host = "https://uploads.github.com" if data is not None else "https://api.github.com"
        repository_path = f"/repos/{self.repository}"
        if path != repository_path and not path.startswith(f"{repository_path}/"):
            raise PublicationError("request outside the publication repository")
        headers = {
            "Authorization": f"Bearer {self._token}",
            "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2026-03-10",
            "User-Agent": "DocWen-release",
        }
        if body is not None:
            data = json.dumps(body).encode("utf-8")
            headers["Content-Type"] = "application/json"
        elif data is not None:
            headers["Content-Type"] = "application/octet-stream"
        request = urllib.request.Request(host + path, data=data, headers=headers, method=method)
        try:
            with self._opener.open(request, timeout=timeout) as response:
                return json.load(response)
        except urllib.error.HTTPError as error:
            retry_after = retry_after_seconds(error.headers.get("Retry-After"))
            limited = bool(retry_after) or error.headers.get("X-RateLimit-Remaining") == "0"
            if limited and not retry_after:
                with suppress(ValueError):
                    retry_after = max(0, float(error.headers.get("X-RateLimit-Reset", "0")) - time.time())
            if limited:
                self._not_before = time.monotonic() + retry_after
            raise ApiError(error.code, retry_after=retry_after, limited=limited) from None

    def get(self, path: str, *, allow_missing: bool = False) -> Any:
        return read_with_retry(lambda timeout: self.request("GET", path, timeout=timeout), allow_missing=allow_missing)

    def artifact_url(self, artifact_id: int, *, timeout: float) -> str:
        """Resolve a fresh signed URL without following the authenticated redirect."""
        if type(artifact_id) is not int or artifact_id <= 0:
            raise PublicationError("positive artifact ID required")
        request = urllib.request.Request(
            f"https://api.github.com/repos/{self.repository}/actions/artifacts/{artifact_id}/zip",
            headers={
                "Authorization": f"Bearer {self._token}",
                "User-Agent": "DocWen-release",
                "Accept": "application/vnd.github+json",
                "X-GitHub-Api-Version": "2026-03-10",
            },
        )
        opener = urllib.request.build_opener(_ArtifactRedirect())
        try:
            with opener.open(request, timeout=timeout):
                raise PublicationError("artifact API did not return a signed redirect")
        except urllib.error.HTTPError as error:
            try:
                if error.code == 302:
                    location = error.headers.get("Location")
                    if not location:
                        raise PublicationError("artifact redirect missing") from None
                    return location
                delay = retry_after_seconds(error.headers.get("Retry-After"))
                limited = bool(delay) or error.headers.get("X-RateLimit-Remaining") == "0"
                if limited and not delay:
                    with suppress(ValueError):
                        delay = max(0, float(error.headers.get("X-RateLimit-Reset", "0")) - time.time())
                raise ApiError(error.code, retry_after=delay, limited=limited) from None
            finally:
                error.close()

    def download_identity(self, path: str, *, timeout: float, size: int) -> dict[str, Any]:
        """Exercise the same public download as a signed-out user with no CLI credentials."""
        import hashlib

        command = [
            "curl",
            "--disable",
            "--silent",
            "--show-error",
            "--fail",
            "--location",
            "--proto",
            "=https",
            "--max-filesize",
            str(size),
            "--write-out",
            "%{stderr}HTTP %{http_code}",
            f"https://github.com{path}",
        ]
        env = {k: v for k, v in os.environ.items() if k.upper() not in {"GH_TOKEN", "GITHUB_TOKEN"}}
        with tempfile.TemporaryFile() as output:
            try:
                result = subprocess.run(command, stdout=output, stderr=subprocess.PIPE, timeout=timeout, env=env)
            except subprocess.TimeoutExpired as error:
                raise PendingRead(
                    command_diagnostic(f"asset download timed out: {path}", "timeout", error.stderr)
                ) from None
            if result.returncode:
                diagnostic = command_diagnostic(f"asset download failed: {path}", result.returncode, result.stderr)
                status = re.search(rb"HTTP ([45]\d\d)$", result.stderr)
                if status:
                    raise ApiError(int(status[1]), diagnostic=diagnostic)
                raise PendingRead(diagnostic)
            if not result.stderr.endswith(b"HTTP 200"):
                raise PublicationError("public release asset did not return HTTP 200")
            length = output.tell()
            output.seek(0)
            digest = hashlib.sha256()
            while chunk := output.read(1024 * 1024):
                digest.update(chunk)
            return {"bytes": length, "sha256": digest.hexdigest()}


def run_artifacts(api: GitHub, run_id: int) -> list[dict[str, Any]]:
    """Enumerate one run including reruns. Never accept a partial or shifting page set."""
    prefix = f"/repos/{api.repository}/actions/runs/{run_id}/artifacts?per_page=100"
    artifacts: list[dict[str, Any]] = []
    seen: set[int] = set()
    total = None
    # Up to 20 attempts, with room for producer, test and verification artifacts.
    for page in range(1, 11):
        listing = api.get(prefix if page == 1 else f"{prefix}&page={page}")
        count = listing.get("total_count")
        rows = listing.get("artifacts")
        require(type(count) is int and 0 <= count <= 1000, "invalid run artifact count")
        require(total is None or count == total, "run artifact count changed")
        total = count
        require(isinstance(rows, list) and len(rows) == min(100, count - len(artifacts)), "incomplete artifact listing")
        for row in rows:
            require(isinstance(row, dict), "invalid run artifact")
            identity = row.get("id")
            require(type(identity) is int and identity > 0 and identity not in seen, "invalid or duplicate artifact ID")
            seen.add(identity)
            artifacts.append(row)
        if len(artifacts) == count:
            return artifacts
    raise PublicationError("run artifact page limit exceeded")
