"""Wait for and bind the ordinary PR source gate without running it twice."""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path

if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from scripts.release.publication_contract import require
from scripts.release.publication_http import GitHub
from scripts.release.source_check_reuse import WORKFLOW, authorize, source_identity


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--head", required=True)
    parser.add_argument("--receipt", type=Path, required=True)
    args = parser.parse_args()
    repository = os.environ["GITHUB_REPOSITORY"]
    require(repository == "ZHYX91/docwen", "native smoke is restricted to its source repository")
    require(re.fullmatch(r"[0-9a-f]{40}", args.head) is not None, "full PR head required")
    checkout = subprocess.check_output(["git", "rev-parse", "HEAD"], text=True).strip()
    require(checkout == os.environ["GITHUB_SHA"], "checkout differs from the native smoke event")
    api = GitHub(repository)
    deadline = time.monotonic() + 3600
    while time.monotonic() < deadline:
        listing = api.request(
            "GET", f"/repos/{repository}/actions/runs?head_sha={args.head}&event=pull_request&per_page=100", timeout=15
        )
        matches = [run for run in listing["workflow_runs"] if run["path"] == WORKFLOW and run["head_sha"] == args.head]
        if matches:
            run = max(matches, key=lambda item: item["id"])
            if run["status"] == "completed":
                require(run["conclusion"] == "success", f"ordinary source gate failed: {run['id']}")
                authorize(api, run["id"])
                args.receipt.parent.mkdir(parents=True, exist_ok=True)
                args.receipt.write_text(
                    json.dumps(
                        {
                            "classification": "UNATTESTED_NATIVE_SMOKE",
                            "sourceGateRun": run["id"],
                            "sourceGateAttempt": run["run_attempt"],
                            "prHead": args.head,
                            "checkoutCommit": checkout,
                            "eventCommit": os.environ["GITHUB_SHA"],
                            **source_identity(Path.cwd()),
                        },
                        indent=2,
                    ),
                    encoding="utf-8",
                )
                print(f"Exact ordinary source gate accepted: {run['id']}", flush=True)
                return
            print(f"Waiting for exact ordinary source gate {run['id']}: {run['status']}", flush=True)
        else:
            print("Waiting for the ordinary PR workflow to start.", flush=True)
        time.sleep(20)
    raise TimeoutError("No successful exact source gate within one hour")


if __name__ == "__main__":
    main()
