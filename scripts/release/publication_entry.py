"""Resolve one workflow route from its selected Git ref and source version."""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import tomllib
from pathlib import Path

if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts.release.publication_client import read_client_source
from scripts.release.publication_contract import PublicationError, canonical_digest, package_names, require


def route(
    *,
    version: str,
    source_ref: str,
    event: str,
    operation: str,
    artifact_id: str,
    resume_id: str,
    artifact_digest: str = "",
    acceptance_id: str = "",
    acceptance_digest: str = "",
    resume_digest: str = "",
    macos_only: bool = False,
) -> dict[str, str]:
    package_names(version)
    require(
        not macos_only
        or (event == "workflow_dispatch" and operation == "verify" and not artifact_id and not resume_id),
        "macOS-only is package verification only; no publication or candidate recovery",
    )
    require(event == "workflow_dispatch", "unsupported publication trigger")
    ids = set()
    digests = set()
    for identity, digest in (
        (artifact_id, artifact_digest),
        (acceptance_id, acceptance_digest),
        (resume_id, resume_digest),
    ):
        require(bool(identity) == bool(digest), "artifact ID and digest must be supplied together")
        if identity:
            require(re.fullmatch("[1-9][0-9]*", identity) is not None, "positive artifact ID required")
            normalized = canonical_digest(digest)
            require(
                identity not in ids and normalized not in digests, "candidate, acceptance and progress must be distinct"
            )
            ids.add(identity)
            digests.add(normalized)
    require(operation in {"verify", "publish"}, "unknown publication operation")
    require(operation != "publish" or bool(artifact_id), "publish requires an exact candidate ID")
    require((operation == "publish") == bool(acceptance_id), "acceptance must be supplied only for publication")
    require(
        source_ref == f"refs/tags/{version}"
        or (source_ref.startswith("refs/heads/") and len(source_ref) > len("refs/heads/")),
        "select a source branch or its matching numeric tag",
    )
    require(
        not resume_id or (bool(artifact_id) and operation == "publish"),
        "resume requires publish and an exact candidate ID",
    )
    return {
        "version": version,
        "source_ref": source_ref,
        "build": str(not artifact_id).lower(),
        "publish": str(operation == "publish").lower(),
        "verify_hosted": str(operation == "verify" and bool(artifact_id)).lower(),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, default=Path.cwd())
    parser.add_argument("--source-ref", required=True)
    parser.add_argument("--commit", required=True)
    parser.add_argument("--event", required=True)
    parser.add_argument("--operation", required=True)
    parser.add_argument("--artifact-id", default="")
    parser.add_argument("--artifact-digest", default="")
    parser.add_argument("--acceptance-id", default="")
    parser.add_argument("--acceptance-digest", default="")
    parser.add_argument("--resume-id", default="")
    parser.add_argument("--resume-digest", default="")
    parser.add_argument("--macos-only", choices=("true", "false"), default="false")
    parser.add_argument("--github-output", type=Path, required=True)
    args = parser.parse_args(argv)
    try:
        source = args.source.resolve(strict=True)
        project = (source / "pyproject.toml").read_bytes()
        version = tomllib.loads(project.decode("utf-8"))["project"]["version"]
        result = route(
            version=version,
            source_ref=args.source_ref,
            event=args.event,
            operation=args.operation,
            artifact_id=args.artifact_id,
            artifact_digest=args.artifact_digest,
            acceptance_id=args.acceptance_id,
            acceptance_digest=args.acceptance_digest,
            resume_id=args.resume_id,
            resume_digest=args.resume_digest,
            macos_only=args.macos_only == "true",
        )
        require(re.fullmatch(r"[0-9a-f]{40}", args.commit) is not None, "invalid source commit")
        subprocess.run(["git", "check-ref-format", args.source_ref], cwd=source, timeout=30, check=True)
        for ref in ("HEAD", f"{args.source_ref}^{{commit}}"):
            actual = subprocess.check_output(
                ["git", "--no-replace-objects", "rev-parse", "--verify", ref], cwd=source, text=True, timeout=30
            ).strip()
            require(actual == args.commit, "checkout and selected source ref differ")
        require(
            project
            == subprocess.check_output(
                ["git", "--no-replace-objects", "cat-file", "blob", f"{args.commit}:pyproject.toml"],
                cwd=source,
                timeout=30,
            ),
            "selected Core version input differs from commit",
        )
        frozen = read_client_source(source, args.commit)
        result["client_version"] = frozen["client"]["version"]
        result["client_asset"] = frozen["client"]["asset"]
        with args.github_output.open("a", encoding="utf-8") as stream:
            for name, value in result.items():
                stream.write(f"{name}={value}\n")
        print(json.dumps(result))
    except (PublicationError, OSError, ValueError, subprocess.SubprocessError) as error:
        print(f"publication entry failed: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
