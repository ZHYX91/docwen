"""The package identity oracle must accept real code and reject stale code."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import pytest
from PyInstaller.archive.writers import CArchiveWriter, ZlibArchiveWriter
from scripts.release.native_audit_smoke import inspect_modules

pytestmark = pytest.mark.contract


def test_native_smoke_entrypoint_loads_without_lint_only_markdown_dependency() -> None:
    script = Path(__file__).resolve().parents[2] / "scripts/release/native_audit_smoke.py"
    result = subprocess.run(
        [
            sys.executable,
            "-I",
            "-c",
            """
import importlib.abc
import runpy
import sys

class MissingLintDependency(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path=None, target=None):
        if fullname.split('.')[0] == 'markdown_it':
            raise ModuleNotFoundError('markdown_it is not a declared build dependency')
        return None

sys.meta_path.insert(0, MissingLintDependency())
script = sys.argv[1]
sys.argv = [script, '--help']
runpy.run_path(script, run_name='__main__')
""",
            str(script),
        ],
        capture_output=True,
        text=True,
        timeout=30,
        check=False,
    )
    assert result.returncode == 0, result.stderr
    assert "--windows-builder-output" in result.stdout
    assert "--binary-dir" in result.stdout


@pytest.mark.parametrize("future", ["", "from __future__ import annotations\n"])
def test_real_embedded_pyz_preserves_source_compile_flags_and_rejects_stale_code(tmp_path: Path, future: str) -> None:
    source = tmp_path / "witness.py"
    source.write_text(future + "def result(value: int) -> int:\n    return value + 1\n", encoding="utf-8")
    code = compile(source.read_bytes(), "a-different-build-root/witness.py", "exec", dont_inherit=True)
    pyz = tmp_path / "PYZ.pyz"
    ZlibArchiveWriter(str(pyz), [("witness", str(source), "PYMODULE")], code_dict={"witness": code})
    archive = tmp_path / "native-archive.pkg"
    CArchiveWriter(str(archive), [("PYZ.pyz", str(pyz), False, "z")], pylib_name="python312")

    result = inspect_modules(archive, {"witness": str(source)})
    assert result["witness"]["compiledSourceStructurallyEqual"] is True

    # A stale payload must fail the same oracle, even though the module name exists.
    source.write_text(future + "def result(value: int) -> int:\n    return value + 2\n", encoding="utf-8")
    with pytest.raises(RuntimeError, match="frozen_module_code_differs:witness"):
        inspect_modules(archive, {"witness": str(source)})
