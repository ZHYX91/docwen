"""Record native smoke identities without creating a publication receipt."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import subprocess
from pathlib import Path


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--artifact-dir", type=Path, action="append", required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    repo = Path(__file__).resolve().parents[2]
    artifacts = []
    for folder in args.artifact_dir:
        for path in sorted(folder.glob("*")):
            if not path.is_file() or not path.name.endswith((".zip", ".tar.gz", ".msix", ".msix.json")):
                continue
            with path.open("rb") as stream:
                digest = hashlib.file_digest(stream, "sha256").hexdigest()
            artifacts.append({"path": str(path), "bytes": path.stat().st_size, "sha256": digest})
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(
        json.dumps(
            {
                "classification": "UNATTESTED_NATIVE_SMOKE",
                "sourceCommit": subprocess.check_output(
                    ["git", "-c", f"safe.directory={repo}", "rev-parse", "HEAD"], cwd=repo, text=True
                ).strip(),
                "sourceTree": subprocess.check_output(
                    ["git", "-c", f"safe.directory={repo}", "rev-parse", "HEAD^{tree}"], cwd=repo, text=True
                ).strip(),
                "lockSha256": hashlib.sha256((repo / "uv.lock").read_bytes()).hexdigest(),
                "host": {
                    "platform": platform.platform(),
                    "machine": platform.machine(),
                    "python": platform.python_version(),
                },
                "runId": os.environ.get("GITHUB_RUN_ID"),
                "attempt": os.environ.get("GITHUB_RUN_ATTEMPT"),
                "job": os.environ.get("GITHUB_JOB"),
                "jobStatusAtInventory": os.environ.get("NATIVE_JOB_STATUS"),
                "artifacts": artifacts,
                "limitations": "No attested producer, official publication candidate, signing certificate, Store submission or installation qualification. Build scripts' PRODUCTION_PAYLOAD_VERIFIED denotes their source/payload contract only.",
            },
            indent=2,
        ),
        encoding="utf-8",
    )


if __name__ == "__main__":
    main()
