"""Synthetic profile check report for archive publication contracts."""

from typing import Any


def profile_report() -> dict[str, Any]:
    return {
        "status": "passed",
        "profiles": {
            version: {
                "manualRollback": "restored-original-bytes",
                "futureVersionRejected": True,
                "repeatLaunchStable": True,
                "originalConfig": {"gui.toml": {"bytes": 1, "sha256": "a" * 64}},
                **{key: {"bytes": 1, "sha256": "b" * 64} for key in ("source", "docx", "markdown")},
            }
            for version in ("0.9.0", "0.24.2")
        },
    }
