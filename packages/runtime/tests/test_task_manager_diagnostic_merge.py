"""Runtime diagnostics retain each distinct artifact and source occurrence."""

import pytest

from docwen_core.models.result import ConversionDiagnostic
from docwen_runtime.engine.task_manager import TaskManager

pytestmark = pytest.mark.unit


def test_diagnostic_deduplication_keeps_distinct_artifact_bindings() -> None:
    first = ConversionDiagnostic(
        level="warning",
        message="page unknown",
        code="resource_page_unresolved",
        artifact_id="resource.one",
    )
    second = ConversionDiagnostic(
        level="warning",
        message="page unknown",
        code="resource_page_unresolved",
        artifact_id="resource.two",
    )

    merged = TaskManager._merge_diagnostics([first], [second], [first])

    assert [diagnostic.artifact_id for diagnostic in merged] == ["resource.one", "resource.two"]


def test_diagnostic_deduplication_respects_distinct_source_evidence() -> None:
    from dataclasses import replace

    from docwen_core.models.result import DiagnosticRange, DiagnosticSource

    first = ConversionDiagnostic(
        "warning",
        "same",
        "docwen.markdown.navigation.unresolved",
        evidence_schema="docwen.machine.diagnostic_evidence.v1",
        source=DiagnosticSource("source", "a" * 64),
        range=DiagnosticRange(1, 3),
    )
    other = replace(first, range=DiagnosticRange(4, 6))
    related = replace(first, related_ranges=(DiagnosticRange(7, 8),))
    changed = replace(first, source=DiagnosticSource("source", "b" * 64))
    assert TaskManager._merge_diagnostics([first, other, related], [changed, replace(first)]) == [
        first,
        other,
        related,
        changed,
    ]
