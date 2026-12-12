"""A terminal list snapshot must not authorize an unfinished run detail."""

from __future__ import annotations

from copy import deepcopy

import pytest
from scripts.release import native_source_gate as gate
from scripts.release.publication_contract import PublicationError

pytestmark = pytest.mark.unit
HEAD = "a" * 40
REPOSITORY = "ZHYX91/docwen"


def run_detail(**changes):
    return {
        "id": 17,
        "path": gate.WORKFLOW,
        "event": "pull_request",
        "head_sha": HEAD,
        "repository": {"full_name": REPOSITORY},
        "head_repository": {"full_name": REPOSITORY},
        "status": "completed",
        "conclusion": "success",
        "run_attempt": 2,
        **changes,
    }


class SourceAPI:
    repository = REPOSITORY

    def __init__(self, details):
        self.details = iter(details)

    def request(self, method, path, *, timeout):
        assert method == "GET"
        if "?head_sha=" in path:
            return {"workflow_runs": [run_detail()]}
        assert path == f"/repos/{REPOSITORY}/actions/runs/17"
        return next(self.details)


def clock_and_authorizations(monkeypatch):
    clock = [0.0]
    accepted = []
    monkeypatch.setattr(gate.time, "monotonic", lambda: clock[0])
    monkeypatch.setattr(gate.time, "sleep", lambda seconds: clock.__setitem__(0, clock[0] + seconds))
    monkeypatch.setattr(gate, "authorize", lambda api, run_id, *, run_snapshot: accepted.append((run_id, run_snapshot)))
    return clock, accepted


@pytest.mark.parametrize("initial", [run_detail(status="in_progress", conclusion=None), run_detail(run_attempt=1)])
def test_native_gate_waits_for_current_detail_then_binds_that_same_snapshot(monkeypatch, initial):
    clock, accepted = clock_and_authorizations(monkeypatch)
    ready = run_detail()
    result = gate.wait_for_source_gate(SourceAPI([deepcopy(initial), ready]), HEAD, deadline=60)
    assert clock[0] == 20
    assert result is ready
    assert accepted == [(17, ready)]
    assert accepted[0][1] is ready


@pytest.mark.parametrize(
    "changes",
    [
        {"id": 18},
        {"path": ".github/workflows/other.yml"},
        {"event": "push"},
        {"head_sha": "b" * 40},
        {"repository": {"full_name": "fork/docwen"}},
        {"head_repository": {"full_name": "fork/docwen"}},
        {"run_attempt": 0},
        {"status": "mystery", "conclusion": None},
        {"conclusion": "failure"},
        {"conclusion": "cancelled"},
        {"conclusion": "skipped"},
    ],
)
def test_native_gate_rejects_identity_changes_and_terminal_failures_without_waiting(monkeypatch, changes):
    clock, accepted = clock_and_authorizations(monkeypatch)
    with pytest.raises(PublicationError):
        gate.wait_for_source_gate(SourceAPI([run_detail(**changes)]), HEAD, deadline=60)
    assert clock[0] == 0
    assert accepted == []


def test_native_gate_does_not_turn_an_unfinished_detail_into_success_at_deadline(monkeypatch):
    clock, accepted = clock_and_authorizations(monkeypatch)
    with pytest.raises(TimeoutError):
        gate.wait_for_source_gate(SourceAPI([run_detail(status="in_progress", conclusion=None)]), HEAD, deadline=1)
    assert clock[0] == 20
    assert accepted == []
