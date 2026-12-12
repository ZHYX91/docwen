"""Sparse, source-owned projections for Markdown preprocessing and parsing."""

from __future__ import annotations

from bisect import bisect_right
from collections.abc import Callable, Iterator
from dataclasses import dataclass

from docwen_core.models.semantic_document import SemanticGeneratedSource, SemanticMarkdownSource


@dataclass(frozen=True, slots=True)
class Run:
    """A copied slice maps linearly; an atomic replacement owns its entire input."""

    length: int
    start: int
    end: int
    copied: bool = False


class MarkdownProjection:
    """Positions are always in the previous stage until finish() validates the new text."""

    def __init__(
        self, text: str, input_id: str, sha256: str, base: int = 0, *, check: Callable[[], None] | None = None
    ):
        self.check = check
        self._operations = 0
        self.input_id = input_id
        self.sha256 = sha256
        self.text = text
        self.runs = [Run(len(text), base, base + len(text), True)] if text else []
        self.ends = [len(text)] if text else []
        self._edits: list[tuple[int, int, str, tuple[Run, ...]]] = []
        self.current_link: SemanticMarkdownSource | SemanticGeneratedSource | None = None
        self.definitions: dict[str, tuple[int, int]] = {}

    def poll(self) -> None:
        self._operations += 1
        if self.check and self._operations % 256 == 0:
            self.check()

    def slice(self, start: int, end: int) -> Iterator[Run]:
        self.poll()
        if not 0 <= start <= end <= len(self.text):
            raise ValueError("Markdown projection outside source")
        i = bisect_right(self.ends, start)
        while start < end:
            run = self.runs[i]
            stop = min(end, self.ends[i])
            if run.copied:
                first = run.end - (self.ends[i] - start)
                yield Run(stop - start, first, first + stop - start, True)
            else:
                yield Run(stop - start, run.start, run.end)
            i += 1
            start = stop

    def view(self, start: int, end: int) -> MarkdownProjection:
        """A child parser owns a contiguous slice and a shared definition scope."""
        child = MarkdownProjection("", self.input_id, self.sha256, check=self.check)
        child.text = self.text[start:end]
        child.definitions = self.definitions
        child.runs = list(self.slice(start, end))
        pos = 0
        for run in child.runs:
            pos += run.length
            child.ends.append(pos)
        return child

    def origin(
        self, start: int, end: int, reference: str | None = None
    ) -> SemanticMarkdownSource | SemanticGeneratedSource:
        runs = [r for r in self.slice(start, end) if r.start < r.end]
        if not runs:
            return SemanticGeneratedSource("Markdown decoration")
        left, right = runs[0].start, runs[-1].end
        definition = self.definitions.get(reference) if reference else None
        return SemanticMarkdownSource(
            self.input_id,
            self.sha256,
            left,
            right,
            definition[0] if definition else None,
            definition[1] if definition else None,
            tuple((r.start, r.end) for r in runs) if len(runs) > 1 or not runs[0].copied else (),
        )

    def edit(self, start: int, end: int, replacement: str, *, runs: tuple[Run, ...] | None = None) -> None:
        if not 0 <= start <= end <= len(self.text) or (self._edits and start < self._edits[-1][1]):
            raise ValueError("Unordered Markdown projection")
        if self.text[start:end] == replacement and runs is None:
            return
        if runs is None:
            if not replacement:
                runs = ()
            elif start == end:
                runs = (Run(len(replacement), 0, 0),)
            else:
                old = tuple(self.slice(start, end))
                source = [r for r in old if r.start < r.end]
                runs = (
                    (Run(len(replacement), source[0].start, source[-1].end),)
                    if source
                    else (Run(len(replacement), 0, 0),)
                )
        if sum(r.length for r in runs) != len(replacement):
            raise ValueError("Markdown projection length mismatch")
        self._edits.append((start, end, replacement, runs))

    def project_link(self, start: int, end: int, value: str, label_start: int, label: str) -> None:
        """Preserve copied labels separately from projected delimiters and destination."""
        offset = 1 if value.startswith("[" + label + "](") else 0
        if value.startswith("[[") and value.endswith("|" + label + "]]"):
            offset = len(value) - len(label) - 2
        if label and (offset or value == label):
            self.edit(start, label_start, value[:offset])
            self.edit(label_start + len(label), end, value[offset + len(label) :])
        else:
            self.edit(start, end, value)
        self.current_link = None

    def finish(self, result: str) -> str:
        if not self._edits:
            if self.text != result:
                raise ValueError("Untracked Markdown edit")
            return result
        runs: list[Run] = []
        ends: list[int] = []
        pos = 0

        def add(run: Run) -> None:
            nonlocal pos
            pos += run.length
            if runs and run.copied and runs[-1].copied and runs[-1].end == run.start:
                previous = runs.pop()
                ends.pop()
                run = Run(previous.length + run.length, previous.start, run.end, True)
            runs.append(run)
            ends.append(pos)

        cursor = 0
        for start, end, value, insert in self._edits:
            self.poll()
            if not result.startswith(self.text[cursor:start], pos):
                raise ValueError("Untracked Markdown prefix")
            for run in self.slice(cursor, start):
                add(run)
            if not result.startswith(value, pos):
                raise ValueError("Unexpected Markdown replacement")
            for run in insert:
                add(run)
            cursor = end
        if result[pos:] != self.text[cursor:]:
            raise ValueError("Untracked Markdown suffix")
        for run in self.slice(cursor, len(self.text)):
            add(run)
        self.runs, self.ends, self.text = runs, ends, result
        self._edits.clear()
        return result
