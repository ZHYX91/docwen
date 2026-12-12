"""Bind a new release destination to the caller's name and directory identities."""

from __future__ import annotations

import os
import stat
from pathlib import Path

from scripts.release.publication_contract import PublicationError


class NewDestination:
    """Check the original path without resolving a link into a different destination."""

    def __init__(self, path: Path, message: str, error: type[RuntimeError] = PublicationError):
        self.path = path.absolute()
        self.message = message
        self.error = error
        self.parents: dict[Path, os.stat_result] = {}
        if (
            not path.name
            or ".." in self.path.parts
            or (
                os.name == "nt"
                and any(
                    ":" in part or part.endswith((" ", ".")) or Path(part).is_reserved() for part in self.path.parts[1:]
                )
            )
        ):
            raise error(message)
        self.check()

    @classmethod
    def bind(
        cls, requested: Path | NewDestination, message: str, error: type[RuntimeError] = PublicationError
    ) -> NewDestination:
        """Standalone publication admits paths. Builds must retain their original directory identities."""
        if isinstance(requested, NewDestination):
            requested.check()
            return requested
        return cls(requested, message, error)

    def under(self, root: os.stat_result) -> bool:
        # Different path spellings (including Windows drive aliases) may
        # designate the same work directory.
        self.check()
        return any(os.path.samestat(directory, root) for directory in self.parents.values())

    def check(self, *, create_parents: bool = False) -> Path:
        # Walk from the volume down. Never inspect or create a child through a
        # linked parent. Bind newly created parents before staging any bytes.
        for parent in reversed(self.path.parents):
            try:
                current = parent.lstat()
            except FileNotFoundError:
                if parent in self.parents:
                    raise self.error(self.message) from None
                if not create_parents:
                    return self.path
                parent.mkdir()
                current = parent.lstat()
            if (
                not stat.S_ISDIR(current.st_mode)
                or getattr(current, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
                or not current.st_ino
                or not os.path.samestat(self.parents.setdefault(parent, current), current)
            ):
                raise self.error(self.message)
        try:
            self.path.lstat()
        except FileNotFoundError:
            return self.path
        raise self.error(self.message)
