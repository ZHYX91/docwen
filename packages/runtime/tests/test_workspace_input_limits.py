"""The runtime must not materialize more bytes than the admitted input declares."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest

from docwen_core.models.file_ref import (
    MANAGED_INPUT_SHA256_METADATA_KEY,
    MANAGED_INPUT_SIZE_BYTES_METADATA_KEY,
    FileRef,
)
from docwen_core.models.resolved_numbering import MAX_RESOLVED_NUMBERING_RESOURCE_BYTES
from docwen_runtime.workspace.manager import TypedInputIntegrityError, WorkspaceManager

pytestmark = pytest.mark.integration


def declared(path: Path, data: bytes, *, role: str = "source", managed: bool = False) -> FileRef:
    path.write_bytes(data)
    digest_key = MANAGED_INPUT_SHA256_METADATA_KEY if managed else "machine_input_sha256"
    size_key = MANAGED_INPUT_SIZE_BYTES_METADATA_KEY if managed else "machine_input_size_bytes"
    return FileRef(
        path=str(path),
        format="resource",
        category="other",
        input_role=role,
        logical_path=path.name,
        metadata={digest_key: hashlib.sha256(data).hexdigest(), size_key: len(data)},
    )


@pytest.mark.parametrize("role", ["neutral_document", "numbering_export_plan", "source", "linked_resource"])
@pytest.mark.parametrize("managed", [False, True])
def test_wrong_size_is_rejected_before_destination_creation(tmp_path, monkeypatch, role, managed):
    path = tmp_path / "file.json"
    data = (
        b"x" * (MAX_RESOLVED_NUMBERING_RESOURCE_BYTES + 1)
        if role in {"neutral_document", "numbering_export_plan"}
        else b"admitted"
    )
    ref = declared(path, data, role=role, managed=managed)
    if role in {"source", "linked_resource"}:
        path.write_bytes(data + b"more")
    manager = WorkspaceManager(tmp_path / "workspaces")
    original = Path.open

    def checked_open(self, mode="r", *args, **kwargs):
        assert mode != "xb" or self.parent.name != "inputs"
        return original(self, mode, *args, **kwargs)

    monkeypatch.setattr(Path, "open", checked_open)
    with pytest.raises(TypedInputIntegrityError):
        manager.create("oversize", str(path), (ref,))
    assert not len(manager) and not list(Path(manager.root_dir).iterdir())


@pytest.mark.parametrize("mutation", ["growth", "truncation", "same-size"])
def test_source_mutation_after_first_chunk_stops_at_the_declared_size(tmp_path, monkeypatch, mutation):
    path = tmp_path / "source.json"
    first_chunk = 1024 * 1024
    data = b"x" * (first_chunk + 17)
    ref = declared(path, data, role="neutral_document")
    manager = WorkspaceManager(tmp_path / "workspaces")
    original = Path.open
    writes = []

    def instrument(self, mode="r", *args, **kwargs):
        stream = original(self, mode, *args, **kwargs)
        if mode == "xb" and self.parent.name == "inputs":
            write = stream.write

            def copy(chunk):
                writes.append(len(chunk))
                if len(writes) == 1:
                    with original(path, "r+b") as source:
                        if mutation == "growth":
                            source.truncate(len(data) + first_chunk)
                        elif mutation == "truncation":
                            source.truncate(first_chunk)
                        else:
                            source.seek(first_chunk)
                            source.write(b"y" * 17)
                return write(chunk)

            stream.write = copy
        return stream

    monkeypatch.setattr(Path, "open", instrument)
    with pytest.raises(TypedInputIntegrityError, match="typed input copy failed integrity verification"):
        manager.create("mutated", str(path), (ref,))
    assert writes == ([first_chunk] if mutation == "truncation" else [first_chunk, 17])
    assert not len(manager) and not list(Path(manager.root_dir).iterdir())


def test_limits_apply_per_resource_and_leave_undeclared_inputs_alone(tmp_path):
    manager = WorkspaceManager(tmp_path / "workspaces")
    data = b"x" * MAX_RESOLVED_NUMBERING_RESOURCE_BYTES
    neutral = declared(tmp_path / "doc.json", data, role="neutral_document")
    plan = declared(tmp_path / "plan.json", data, role="numbering_export_plan")
    handle = manager.create("exact", neutral.path, (neutral, plan))
    assert [Path(item.path).stat().st_size for item in handle.input_resources()] == [len(data), len(data)]
    manager.cleanup("exact")
    neutral.metadata.clear()
    Path(neutral.path).write_bytes(data + b"x")
    handle = manager.create("undeclared", neutral.path, (neutral,))
    assert Path(handle.input_path).stat().st_size == len(data) + 1
    manager.cleanup("undeclared")
