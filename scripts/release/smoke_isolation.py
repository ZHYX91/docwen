"""Standard-library-only isolation shared by native package smoke probes."""

from __future__ import annotations

import os
from pathlib import Path


def require(condition: bool, message: str) -> None:
    if not condition:
        raise RuntimeError(message)


def isolated_environment(work: Path) -> dict[str, str]:
    env = os.environ.copy()
    for name in ("PYTHONPATH", "PYTHONHOME", "DOCWEN_WORKSPACE_ROOT", "DOCWEN_RUNTIME_ROOT"):
        env.pop(name, None)
    env.update(PYTHONUTF8="1", PYTHONIOENCODING="utf-8", DOCWEN_LOG_TO_TEMP="")
    for key, directory in (("CONFIG", "config"), ("DATA", "data"), ("LOG", "logs")):
        path = work / directory
        path.mkdir()
        env[f"DOCWEN_{key}_DIR"] = str(path)
    # Same internal isolation hooks as the native packaged verifier; no user's
    # saved compression mode, config, logs or workspace can affect these cases.
    (work / "config" / "image.toml").write_text('compress_mode = "lossless"\n', encoding="utf-8")
    governed = work / "workspace"
    governed.mkdir()
    (governed / "README.md").write_text("# DocWen 本地工作区\n", encoding="utf-8")
    for name in ("runtime", "system"):
        (governed / "temp" / name).mkdir(parents=True)
    env["DOCWEN_WORKSPACE_ROOT"] = str(governed)
    env["DOCWEN_RUNTIME_ROOT"] = str(governed / "temp" / "runtime")
    for key in ("TEMP", "TMP", "TMPDIR"):
        env[key] = str(governed / "temp" / "system")
    return env
