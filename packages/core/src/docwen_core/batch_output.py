"""Worker-local binding for shared protection of a single local batch."""

from __future__ import annotations

import os
import sys
import threading
from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar

from docwen_core.paths import filesystem_path

current_batch_outputs: ContextVar[BatchOutputGuard | None] = ContextVar("current_batch_outputs", default=None)


def _key(path: str) -> str:
    absolute = filesystem_path(os.path.abspath(path), force_extended=sys.platform == "win32")
    return os.path.normcase(os.path.realpath(absolute))


def _identity(path: str) -> tuple[int, int] | None:
    try:
        info = filesystem_path(path).stat()
    except FileNotFoundError:
        return None
    return (info.st_dev, info.st_ino) if info.st_ino else None


class BatchOutputGuard:
    """Keep batch inputs and committed files out of subsequent overwrite grants."""

    def __init__(self, inputs: tuple[str, ...]):
        self._paths = {_key(path) for path in inputs}
        self._identities: set[tuple[int, int]] = set()
        self._lock = threading.Lock()
        for path in inputs:
            try:
                identity = _identity(path)
            except OSError:
                # Rejected inputs still have their names protected.
                continue
            if identity:
                self._identities.add(identity)

    @contextmanager
    def bind(self) -> Iterator[None]:
        token = current_batch_outputs.set(self)
        try:
            yield
        finally:
            current_batch_outputs.reset(token)

    def check(self, destination: str) -> None:
        if _key(destination) in self._paths or _identity(destination) in self._identities:
            raise ValueError("Cannot overwrite a batch input or an output already delivered by this batch.")

    @contextmanager
    def replacement(self, destination: str, prepared: str) -> Iterator[None]:
        # Finalizer parent locks precede this short commit section. The prepared
        # file keeps its identity on replacement, so no fallible I/O follows it.
        with self._lock:
            key = _key(destination)
            identity = _identity(prepared)
            yield
            self._paths.add(key)
            if identity:
                self._identities.add(identity)
