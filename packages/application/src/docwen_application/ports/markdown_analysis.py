"""Runtime-owned template, configuration and semantic analysis for authored Markdown."""

from collections.abc import Callable
from typing import Any, Protocol

from docwen_core.markdown_analysis import MarkdownAnalysis, MarkdownSource


class MarkdownAnalysisPort(Protocol):
    @property
    def available(self) -> bool:
        """Both analysis and the corresponding bound writer are installed."""
        ...

    def analyze(
        self,
        source: MarkdownSource,
        *,
        options: dict[str, Any],
        cancellation_check: Callable[[], None] | None = None,
    ) -> MarkdownAnalysis:
        """Resolve original sparse declarations against the current runtime snapshot."""
        ...
