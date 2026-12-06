"""The package identity oracle must accept real code and reject stale code."""

from __future__ import annotations

from pathlib import Path

import pytest
from PyInstaller.archive.writers import CArchiveWriter, ZlibArchiveWriter
from scripts.release.native_audit_smoke import inspect_modules

pytestmark = pytest.mark.contract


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
