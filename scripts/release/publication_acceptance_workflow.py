"""Run only trusted default-branch code against the candidate checkout and private evidence digests."""

from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path

if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts.release.publication import fetch_candidate
from scripts.release.publication_acceptance import LIMIT, RECORD, WORKFLOW, verify_declaration, workflow_origin
from scripts.release.publication_contract import (
    MANIFEST_NAME,
    canonical_json,
    file_identity,
    parse_object,
    read_object,
    require,
)
from scripts.release.publication_http import GitHub


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path)
    args = parser.parse_args()
    env = os.environ
    api = GitHub(env["GITHUB_REPOSITORY"])
    origin = workflow_origin(api, int(env["GITHUB_RUN_ID"]), int(env["GITHUB_RUN_ATTEMPT"]), completed=False)
    require(
        env["GITHUB_EVENT_NAME"] == "workflow_dispatch"
        and env["GITHUB_REF"] == origin["ref"]
        and env["GITHUB_SHA"] == origin["commit"] == env["GITHUB_WORKFLOW_SHA"]
        and env["GITHUB_WORKFLOW_REF"] == f"{api.repository}/{WORKFLOW}@{origin['ref']}"
        and env["GITHUB_ACTOR"] == origin["actor"]["login"]
        and env["GITHUB_TRIGGERING_ACTOR"] == origin["triggering_actor"]["login"],
        "unexpected acceptance dispatch",
    )
    raw = env["DECLARATION"].encode("utf-8")
    require(0 < len(raw) <= LIMIT, "invalid declaration length")
    declaration = parse_object(raw)
    commit = declaration.get("sourceCommit")
    require(
        isinstance(commit, str)
        and bool(re.fullmatch("[0-9a-f]{40}", commit))
        and declaration.get("repository") == api.repository,
        "invalid declaration source",
    )
    assert isinstance(commit, str)
    if args.source is None:
        with Path(env["GITHUB_OUTPUT"]).open("a", encoding="utf-8") as output:
            print(f"commit={commit}", file=output)
        return

    artifact_id = declaration.get("artifactId")
    digest = declaration.get("artifactDigest")
    version = declaration.get("version")
    require(
        type(artifact_id) is int
        and artifact_id > 0
        and isinstance(digest, str)
        and bool(re.fullmatch("sha256:[0-9a-f]{64}", digest))
        and isinstance(version, str),
        "invalid candidate identity",
    )
    assert isinstance(artifact_id, int) and isinstance(digest, str) and isinstance(version, str)
    temp = Path(env["RUNNER_TEMP"])
    candidate = temp / "docwen-acceptance-candidate"
    fetch_candidate(
        api,
        output=candidate,
        artifact_id=artifact_id,
        digest=digest,
        repository=api.repository,
        version=version,
        commit=commit,
        source=args.source,
    )
    metadata = candidate / MANIFEST_NAME
    verify_declaration(
        declaration,
        read_object(metadata),
        artifact_id=artifact_id,
        digest=digest,
        manifest_sha256=file_identity(metadata)["sha256"],
        source=args.source,
    )
    record = canonical_json({"schema": "docwen-candidate-acceptance-v1", "origin": origin, "declaration": declaration})
    require(len(record) <= LIMIT, "acceptance record too large")
    with (temp / RECORD).open("xb") as output:
        output.write(record)


if __name__ == "__main__":
    main()
