from __future__ import annotations

import copy
import functools
import http.client
import json
from pathlib import Path

import pytest
from scripts.release import publication_session
from scripts.release.publication_contract import PublicationError, read_object
from scripts.release.publication_http import ApiError, PendingRead, read_with_retry
from scripts.release.publication_session import ReleaseSession
from tests.support.publication import VERSION, Clock
from tests.test_repo.test_publication_acceptance import admitted
from tests.test_repo.test_publication_client import prepared  # noqa: F401

pytestmark = pytest.mark.unit


@pytest.fixture
def session(tmp_path: Path, monkeypatch: pytest.MonkeyPatch, request):
    api = admitted(request.getfixturevalue("prepared"), monkeypatch)
    directory = api.directory
    clock = Clock()
    monkeypatch.setattr(
        publication_session, "read_with_retry", functools.partial(read_with_retry, clock=clock.time, sleep=clock.sleep)
    )
    monkeypatch.setattr(ReleaseSession, "verify_provenance", lambda self: None)
    receipt = tmp_path / "progress.json"

    def create():
        return ReleaseSession(
            api,
            directory,
            receipt,
            restored_progress=receipt.read_bytes() if receipt.exists() else None,
            **api.args,
        )

    return api, create, receipt, clock


@pytest.mark.parametrize("lost", ["create", "upload", "publish"])
def test_lost_write_response_is_reconciled_without_repeating_the_write(session, lost: str) -> None:
    api, create, receipt, clock = session
    api.lost.add(lost)
    result = create().publish(notes="Release notes")
    assert result["stage"] == "published-awaiting-readback"
    assert api.downloads == []
    assert len(api.writes) == 9  # one draft, seven public assets, one publish
    assert len({path for _, path in api.writes}) == 9
    assert clock.delays[:2] == [2, 4]
    assert read_object(receipt)["releaseId"] == 30
    assert create().verify_published()["stage"] == "verified"
    assert len(api.downloads) == 7
    assert not any(path.endswith("/immutable-releases") for path in api.reads)


@pytest.mark.parametrize(
    "failure", [None, "duplicate", "missing", "changed-id", "changed-acceptance", "changed-commit"]
)
def test_interrupted_draft_without_id_requires_unique_release_and_bound_readback(session, monkeypatch, failure):
    api, create, receipt, _ = session
    original = api.request

    def interrupted(method, path, **kwargs):
        result = original(method, path, **kwargs)
        if method == "POST" and path.endswith("/releases"):
            raise KeyboardInterrupt
        return result

    monkeypatch.setattr(api, "request", interrupted)
    with pytest.raises(KeyboardInterrupt):
        create().publish(notes="Release notes")
    pending = read_object(receipt)
    assert pending["pending"] == "create-draft" and "releaseId" not in pending
    with pytest.raises(ApiError) as error:
        api.get(f"/repos/{api.repository}/releases/tags/{VERSION}")
    assert error.value.status == 404
    api.reads.clear()
    api.release["target_commitish"] = "main"
    if failure == "changed-commit":
        api.tag = {"object": {"type": "commit", "sha": "f" * 40}}

    def resumed(method, path, **kwargs):
        result = original(method, path, **kwargs)
        if "/releases?per_page=" in path:
            if failure == "missing":
                return []
            if path.endswith("page=1"):
                return [{"tag_name": str(index)} for index in range(99)] + result
            return result if failure == "duplicate" else []
        if method == "GET" and path.endswith("/releases/30"):
            if failure == "changed-id":
                result["id"] += 1
            elif failure == "changed-acceptance":
                result["body"] = result["body"].replace("acceptance:", "acceptance:1")
        return result

    monkeypatch.setattr(api, "request", resumed)
    if failure:
        with pytest.raises(PublicationError):
            create().publish(notes="Release notes")
        assert read_object(receipt)["pending"] == "create-draft"
        assert len(api.writes) == 1
    else:
        assert create().publish(notes="Release notes")["stage"] == "published-awaiting-readback"
        assert any(path.endswith("page=2") for path in api.reads)
        assert any(path.endswith("/releases/30") for path in api.reads)
    assert sum(path.endswith("/releases") for _, path in api.writes) == 1


def test_receipt_requires_explicit_resume_and_never_rewrites_terminal_result(session):
    api, create, receipt, _ = session
    first = create()
    stale = create()
    first.publish(notes="Release notes")
    progress = receipt.read_bytes()
    with pytest.raises(PublicationError, match="explicit recovery"):
        ReleaseSession(api, api.directory, receipt, **api.args)
    with pytest.raises(FileExistsError):
        stale.save(stage="prepared")
    assert receipt.read_bytes() == progress
    current = create()
    current.verify_published()
    verified = receipt.read_bytes()
    with pytest.raises(PublicationError, match="terminal"):
        current.save(stage="prepared")
    with pytest.raises(PublicationError, match="terminal"):
        create()
    assert receipt.read_bytes() == verified


def test_cleanup_blocker_preserves_verified_receipt(session, monkeypatch, capsys):
    from tools import workspace_cleanup

    api, create, receipt, _ = session
    create().publish(notes="Release notes")
    writes = api.writes[:]

    def blocked(directory, path, *, expected_artifact_id, expected_artifact_digest):
        assert (directory, path) == (api.directory, receipt)
        assert expected_artifact_id == api.args["artifact_id"]
        assert expected_artifact_digest == api.args["artifact_digest"]
        raise workspace_cleanup.HousekeepingError("missing owner")

    monkeypatch.setattr(workspace_cleanup, "plan_published_candidate", blocked)
    assert create().verify_published()["stage"] == "verified"
    assert read_object(receipt)["stage"] == "verified"
    assert "cleanup blocked, candidate retained" in capsys.readouterr().err
    assert api.writes == writes


def test_published_readback_failure_can_resume_without_any_write(session) -> None:
    api, create, receipt, _ = session
    api.bad_download = True
    assert create().publish(notes="Release notes")["stage"] == "published-awaiting-readback"
    with pytest.raises(PublicationError, match="remote bytes mismatch"):
        create().verify_published()
    assert read_object(receipt)["stage"] == "published-awaiting-readback"
    writes = api.writes[:]
    api.bad_download = False
    assert create().publish(notes="Release notes")["stage"] == "published-awaiting-readback"
    assert create().verify_published()["stage"] == "verified"
    assert api.writes == writes


def test_draft_asset_identity_mismatch_prevents_publication(session, monkeypatch: pytest.MonkeyPatch) -> None:
    """The draft is pinned by the platform size and digest, not by a second byte download."""

    api, create, receipt, _ = session
    original = api.request

    def tampered(method: str, path: str, **kwargs):
        result = original(method, path, **kwargs)
        if method == "GET" and isinstance(result, dict) and result.get("assets"):
            result = copy.deepcopy(result)
            result["assets"][-1]["digest"] = "sha256:" + "0" * 64
        return result

    monkeypatch.setattr(api, "request", tampered)
    with pytest.raises(PublicationError, match="remote asset mismatch"):
        create().publish(notes="Release notes")
    assert api.release["draft"] is True
    assert not any(method == "PATCH" for method, _ in api.writes)
    assert read_object(receipt)["stage"] != "verified"


@pytest.mark.parametrize(
    "error",
    [
        ApiError(429, retry_after=30, limited=True),
        ApiError(403, retry_after=30, limited=True),
    ],
)
def test_explicit_rate_limit_rejection_can_retry_from_same_receipt(
    session,
    monkeypatch: pytest.MonkeyPatch,
    error: ApiError,
) -> None:
    api, create, receipt, _ = session
    original = api.request
    rejected = True

    def rate_limited(method, path, **kwargs):
        nonlocal rejected
        if rejected and method == "POST" and path.endswith("/releases"):
            api.writes.append((method, path))
            raise error
        return original(method, path, **kwargs)

    monkeypatch.setattr(api, "request", rate_limited)
    with pytest.raises(ApiError):
        create().publish(notes="Release notes")

    first_writes = list(api.writes)
    assert api.release is None
    assert read_object(receipt)["pending"] is None
    assert sum(path.endswith("/releases") for _method, path in first_writes) == 1

    rejected = False
    result = create().publish(notes="Release notes")

    assert result["stage"] == "published-awaiting-readback"
    assert read_object(receipt)["releaseId"] == 30
    assert sum(path.endswith("/releases") for _method, path in api.writes) == 2


def test_process_interruption_after_upload_resumes_the_pending_write(session, monkeypatch: pytest.MonkeyPatch) -> None:
    api, create, receipt, _ = session
    original = api.request

    def interrupted(method, path, **kwargs):
        result = original(method, path, **kwargs)
        if method == "POST" and "/assets?" in path:
            raise KeyboardInterrupt
        return result

    monkeypatch.setattr(api, "request", interrupted)
    with pytest.raises(KeyboardInterrupt):
        create().publish(notes="Release notes")
    assert read_object(receipt)["pending"].startswith("upload:")
    monkeypatch.setattr(api, "request", original)
    assert create().publish(notes="Release notes")["stage"] == "published-awaiting-readback"
    assert len(api.writes) == 9


@pytest.mark.parametrize("failure", ["lint", "run", "digest", "expired"])
def test_missing_or_failed_candidate_prevents_every_write(session, failure: str) -> None:
    api, create, _, _ = session
    if failure == "lint":
        api.jobs["jobs"][0]["conclusion"] = "failure"
    elif failure == "run":
        api.run["head_branch"] = "main"
    elif failure == "expired":
        api.artifact["expired"] = True
    else:
        api.artifact["digest"] = "sha256:" + "f" * 64
    with pytest.raises(PublicationError):
        create().publish(notes="Release notes")
    assert api.writes == []


def test_exact_published_release_is_read_only_until_independent_verification(session) -> None:
    api, create, _, _ = session
    create().publish(notes="Release notes")
    writes = api.writes[:]
    assert create().publish(notes="Release notes")["stage"] == "published-awaiting-readback"
    assert api.writes == writes
    assert api.downloads == []
    assert create().verify_published()["stage"] == "verified"
    assert len(api.downloads) == 7
    assert api.writes == writes


def test_nonimmutable_publication_never_reports_verified_or_downloads_assets(session, monkeypatch) -> None:
    api, create, receipt, _ = session
    original = api.request

    def mutable_release(method, path, **kwargs):
        result = original(method, path, **kwargs)
        if method == "PATCH":
            api.release["immutable"] = False
            result["immutable"] = False
        return result

    monkeypatch.setattr(api, "request", mutable_release)
    with pytest.raises(PublicationError, match="budget exhausted"):
        create().publish(notes="Release notes")
    assert len(api.writes) == 9
    assert api.downloads == []
    assert read_object(receipt)["stage"] == "published-awaiting-readback"


def test_foreign_draft_is_never_modified(session) -> None:
    api, create, _, _ = session
    api.release = {"id": 31, "tag_name": VERSION, "prerelease": False, "draft": True, "body": "different candidate"}
    with pytest.raises(PublicationError, match="another candidate"):
        create().publish(notes="Release notes")
    assert api.writes == []


def test_pending_create_cannot_adopt_another_sessions_draft_with_identical_inputs(session, monkeypatch):
    api, create, receipt, _ = session
    other = receipt.with_name("second-run.json")
    original = api.request
    requests = []

    def interleaved(method, path, **kwargs):
        if method == "POST" and path.endswith("/releases"):
            progress = read_object(other if requests else receipt)
            assert progress["pending"] == "create-draft" and "releaseId" not in progress
            assert f"creation:{progress['draftCreationId']} -->" in kwargs["body"]["body"]
            requests.append(progress["draftCreationId"])
            if len(requests) == 2:
                original(method, path, **kwargs)
            raise KeyboardInterrupt
        return original(method, path, **kwargs)

    monkeypatch.setattr(api, "request", interleaved)
    with pytest.raises(KeyboardInterrupt):
        create().publish(notes="Same candidate")
    assert api.release is None
    with pytest.raises(KeyboardInterrupt):
        ReleaseSession(api, api.directory, other, **api.args).publish(notes="Same candidate")
    assert len(set(requests)) == 2
    monkeypatch.setattr(api, "request", original)
    draft = copy.deepcopy(api.release)
    with pytest.raises(PublicationError, match="draft creation ID"):
        create().publish(notes="Same candidate")
    assert len(api.writes) == 1 and api.release == draft
    assert read_object(receipt)["pending"] == "create-draft" and "releaseId" not in read_object(receipt)
    owner = ReleaseSession(api, api.directory, other, restored_progress=other.read_bytes(), **api.args)
    assert owner.publish(notes="Same candidate")["stage"] == "published-awaiting-readback"
    assert len(api.writes) == 9
    with pytest.raises(PublicationError, match="draft creation ID"):
        create().publish(notes="Same candidate")
    assert len(api.writes) == 9 and read_object(receipt)["pending"] == "create-draft"


@pytest.mark.parametrize("lost_operation", ["create", "upload", "publish"])
def test_fresh_run_cannot_adopt_matching_draft_after_interrupted_write(session, monkeypatch, lost_operation):
    api, create, receipt, _ = session
    original = api.request

    def interrupted(method, path, **kwargs):
        if method == "PATCH" and lost_operation == "publish":
            raise KeyboardInterrupt
        result = original(method, path, **kwargs)
        if method == "POST" and (
            (lost_operation == "create" and path.endswith("/releases"))
            or (lost_operation == "upload" and "/assets?" in path)
        ):
            raise KeyboardInterrupt
        return result

    monkeypatch.setattr(api, "request", interrupted)
    with pytest.raises(KeyboardInterrupt):
        create().publish(notes="Original")
    monkeypatch.setattr(api, "request", original)
    assert api.release["draft"] is True
    original_progress = receipt.read_bytes()
    original_draft = copy.deepcopy(api.release)
    writes = api.writes[:]
    other = receipt.with_name("another-run.json")
    for _ in range(2):
        fresh = ReleaseSession(
            api, api.directory, other, restored_progress=other.read_bytes() if other.exists() else None, **api.args
        )
        with pytest.raises(PublicationError, match="original publication progress"):
            fresh.publish(notes="Other run")
        assert "releaseId" not in read_object(other)
        assert api.writes == writes and api.release == original_draft
        assert receipt.read_bytes() == original_progress


@pytest.mark.parametrize(
    "fault", ["missing", "duplicate", "another-manifest", "bad-marker", "different-id", "different-digest", "drift"]
)
def test_public_readback_rejects_mismatched_binding_before_download_or_cleanup(session, monkeypatch, fault):
    from tools import workspace_cleanup

    api, create, receipt, _ = session
    publisher = create()
    publisher.publish(notes="Original")
    writes = api.writes[:]
    readback = receipt.with_name("another-run.json")
    monkeypatch.setattr(
        workspace_cleanup, "plan_published_candidate", lambda *a, **kw: pytest.fail("cleanup attempted")
    )
    args = dict(api.args)
    if fault not in {"different-id", "different-digest"}:
        del args["acceptance_artifact_id"], args["acceptance_artifact_digest"]
    marker = publisher.binding()
    body = api.release["body"]
    if fault == "missing":
        del api.release["body"]
    elif fault == "duplicate":
        api.release["body"] = body + "\n" + marker
    elif fault == "another-manifest":
        api.release["body"] = body.replace(publisher.identity["manifestSha256"], "a" * 64)
    elif fault == "bad-marker":
        api.release["body"] = body.replace("acceptance:80:", "acceptance:0:")
    elif fault == "different-id":
        args["acceptance_artifact_id"] += 1
    elif fault == "different-digest":
        args["acceptance_artifact_digest"] = "sha256:" + "e" * 64
    reader = ReleaseSession(api, api.directory, readback, **args)
    with pytest.raises(PublicationError, match=r"binding|acceptance"):
        release = reader.load_release()
        reader.save(releaseId=release["id"])
        if fault == "drift":
            api.release["body"] = body.replace("acceptance:80:", "acceptance:81:")
        reader.verify_published()
    assert not readback.exists() or read_object(readback)["stage"] != "verified"
    assert api.writes == writes and not api.downloads


def test_rejected_create_cannot_claim_a_concurrent_matching_draft(session, monkeypatch):
    api, create, receipt, _ = session
    original = api.request

    def concurrent(method, path, **kwargs):
        result = original(method, path, **kwargs)
        if method == "POST" and path.endswith("/releases"):
            raise ApiError(422)
        return result

    monkeypatch.setattr(api, "request", concurrent)
    with pytest.raises(ApiError):
        create().publish(notes="Competing request")
    assert read_object(receipt)["pending"] is None
    monkeypatch.setattr(api, "request", original)
    with pytest.raises(PublicationError, match="original publication progress"):
        create().publish(notes="Competing request")
    assert len(api.writes) == 1 and not api.release["assets"]


@pytest.mark.parametrize("basis", ["exact", "ancestor", "squash"])
def test_publishing_requires_default_branch_acceptance_without_rebuilding(session, basis) -> None:
    api, create, receipt, _ = session
    if basis != "exact":
        api.default_head["sha"] = "e" * 40
    if basis == "squash":
        api.comparison.update(status="diverged", merge_base_commit={"sha": "f" * 40})
    create().publish(notes="Release notes")
    expected = {"exact": "exact-commit", "ancestor": "ancestor", "squash": "identical-tree"}[basis]
    assert read_object(receipt)["acceptedSource"]["basis"] == expected


def test_unmerged_changed_tree_prevents_all_remote_writes(session) -> None:
    api, create, _, _ = session
    api.default_head = {"sha": "e" * 40, "commit": {"tree": {"sha": "f" * 40}}}
    api.comparison.update(status="diverged", merge_base_commit={"sha": "c" * 40})
    with pytest.raises(PublicationError, match="not been accepted"):
        create().publish(notes="Release notes")
    assert api.writes == []


@pytest.mark.parametrize("interruption", ["lost-response", "process-exit"])
def test_branch_candidate_creates_its_tag_once_and_reconciles_interruption(
    tmp_path, monkeypatch, interruption, request
) -> None:
    api = admitted(request.getfixturevalue("prepared"), monkeypatch, source_ref="refs/heads/feature/pr")
    directory = api.directory
    api.run["head_branch"] = "feature/pr"
    api.tag = None
    clock = Clock()
    monkeypatch.setattr(
        publication_session, "read_with_retry", functools.partial(read_with_retry, clock=clock.time, sleep=clock.sleep)
    )
    monkeypatch.setattr(ReleaseSession, "verify_provenance", lambda self: None)
    receipt = tmp_path / "progress.json"

    def create():
        return ReleaseSession(
            api,
            directory,
            receipt,
            restored_progress=receipt.read_bytes() if receipt.exists() else None,
            **api.args,
        )

    if interruption == "lost-response":
        api.lost.add("tag")
    else:
        request = api.request

        def interrupted(method, path, **kwargs):
            result = request(method, path, **kwargs)
            if method == "POST" and path.endswith("/git/refs"):
                raise KeyboardInterrupt
            return result

        monkeypatch.setattr(api, "request", interrupted)
        with pytest.raises(KeyboardInterrupt):
            create().publish(notes="Release notes")
        assert read_object(receipt)["pending"] == "create-tag"
        monkeypatch.setattr(api, "request", request)
    assert create().publish(notes="Release notes")["stage"] == "published-awaiting-readback"
    assert len(api.writes) == 10
    assert sum(path.endswith("/git/refs") for _, path in api.writes) == 1
    assert api.downloads == []


def test_conflicting_tag_is_never_moved(session) -> None:
    api, create, _, _ = session
    api.tag = {"object": {"type": "commit", "sha": "f" * 40}}
    with pytest.raises(PublicationError, match="tag source mismatch"):
        create().publish(notes="Release notes")
    assert api.writes == []


def test_successful_publish_response_with_wrong_identity_keeps_pending_write(session, monkeypatch) -> None:
    api, create, receipt, _ = session
    original = api.request

    def wrong_response(method, path, **kwargs):
        result = original(method, path, **kwargs)
        return {**result, "id": 999} if method == "PATCH" else result

    monkeypatch.setattr(api, "request", wrong_response)
    with pytest.raises(PublicationError, match="release ID changed"):
        create().publish(notes="Release notes")
    assert read_object(receipt)["pending"] == "publish"
    monkeypatch.setattr(api, "request", original)
    assert create().publish(notes="Release notes")["stage"] == "published-awaiting-readback"
    assert len(api.writes) == 9


@pytest.mark.parametrize(
    "error", [TimeoutError(), json.JSONDecodeError("truncated", "{", 1), http.client.IncompleteRead(b"{")]
)
def test_transient_reads_recover_within_one_run(error: Exception) -> None:
    clock = Clock()
    calls = []

    def operation(timeout: float):
        calls.append(timeout)
        if len(calls) == 1:
            raise error
        return "ok"

    assert read_with_retry(operation, clock=clock.time, sleep=clock.sleep) == "ok"
    assert calls == [60, 58]


def test_retry_after_is_respected_and_request_time_consumes_the_same_budget() -> None:
    clock = Clock()
    calls = []

    def operation(timeout: float):
        calls.append(timeout)
        clock.now += 7
        if len(calls) == 1:
            raise ApiError(429, retry_after=12)
        return "ok"

    assert read_with_retry(operation, clock=clock.time, sleep=clock.sleep) == "ok"
    assert clock.delays == [12]
    assert calls == [60, 41]


@pytest.mark.parametrize("error", [ApiError(401), ApiError(403), PublicationError("hash mismatch")])
def test_permission_and_identity_failures_are_not_retried(error: Exception) -> None:
    clock = Clock()

    def operation(_timeout: float):
        raise error

    with pytest.raises(PublicationError):
        read_with_retry(operation, clock=clock.time, sleep=clock.sleep)
    assert clock.delays == []


def test_request_consuming_the_budget_cannot_start_another_attempt() -> None:
    clock = Clock()

    def operation(timeout: float):
        clock.now += timeout
        raise PendingRead("not yet visible")

    with pytest.raises(PublicationError, match="budget exhausted"):
        read_with_retry(operation, clock=clock.time, sleep=clock.sleep)
    assert clock.now == 60
    assert clock.delays == []


@pytest.mark.parametrize("change", ["title", "body", "local", "crlf"])
def test_resume_checks_the_whole_draft_before_writing(session, monkeypatch, change):
    api, create, _, _ = session
    original = api.request

    def interrupt(method, path, **kwargs):
        result = original(method, path, **kwargs)
        if method == "POST" and "/assets?" in path:
            raise KeyboardInterrupt
        return result

    monkeypatch.setattr(api, "request", interrupt)
    notes = "Ready\n\n[Source](https://example.org/source)"
    with pytest.raises(KeyboardInterrupt):
        create().publish(notes=notes)
    monkeypatch.setattr(api, "request", original)
    writes = api.writes[:]
    if change == "crlf":
        api.release["body"] = api.release["body"].replace("\n", "\r\n")
        assert create().publish(notes=notes)["stage"] == "published-awaiting-readback"
        return
    if change == "title":
        api.release["name"] = "other"
    elif change == "body":
        api.release["body"] = api.release["body"].replace(notes, "Ready")
    else:
        notes = "different notes"
    with pytest.raises(PublicationError, match=r"release (title|notes) changed"):
        create().publish(notes=notes)
    assert api.release["draft"] and api.writes == writes


@pytest.mark.parametrize("alias", [False, True])
def test_progress_cannot_pollute_frozen_inventory(session, alias):
    api, _, _, _ = session
    root = api.directory
    if alias:
        root = root / ".." / root.name
    receipt = root / "receipt.json"
    with pytest.raises(PublicationError, match="outside candidate inventory"):
        ReleaseSession(api, api.directory, receipt, **api.args)
    assert not receipt.exists()


@pytest.mark.parametrize("change", ["release", "creation", "empty"])
def test_job_readback_rejects_a_substituted_release_before_download(session, change):
    api, create, receipt, _ = session
    state = create().publish(notes="Original")
    reader = ReleaseSession(api, api.directory, receipt.with_name("verify.json"), **api.args)
    binding = f"{state['releaseId']}:{state['draftCreationId']}:created"
    if change == "release":
        api.release["id"] += 1
    elif change == "creation":
        replacement = "a" if state["draftCreationId"][0] != "a" else "b"
        api.release["body"] = api.release["body"].replace(state["draftCreationId"], replacement * 32)
    with pytest.raises(PublicationError, match=r"release ID changed|draft creation ID|invalid publication readback"):
        reader.bind_readback("" if change == "empty" else binding)
        reader.validate_release(api.release)
    assert not api.downloads


@pytest.mark.parametrize("change", ["prerelease", "notes", "title", "asset"])
def test_readback_rechecks_release_after_last_download(session, monkeypatch, change):
    from tools import workspace_cleanup

    api, create, receipt, _ = session
    publisher = create()
    publisher.publish(notes="Original")
    reader = ReleaseSession(api, api.directory, receipt.with_name("verify.json"), **api.args)
    reader.expected_notes = "Original"
    reader.save(releaseId=reader.load_release()["id"])
    original = api.download_identity

    def change_release(*args, **kwargs):
        result = original(*args, **kwargs)
        if len(api.downloads) == len(reader.assets):
            if change == "asset":
                api.release["assets"][0]["id"] += 999
            elif change == "notes":
                api.release["body"] = api.release["body"].replace("Original", "Changed")
            elif change == "title":
                api.release["name"] = "other"
            else:
                api.release["prerelease"] = True
        return result

    monkeypatch.setattr(api, "download_identity", change_release)
    monkeypatch.setattr(
        workspace_cleanup, "plan_published_candidate", lambda *a, **kw: pytest.fail("premature cleanup")
    )
    with pytest.raises(PublicationError, match=r"release (asset IDs|identity|notes|title)"):
        reader.verify_published()
    assert len(api.downloads) == len(reader.assets)
    assert read_object(reader.receipt)["stage"] != "verified"


def test_resume_preflight_preserves_original_progress_when_main_advances(session) -> None:
    api, create, receipt, _ = session
    create().prepare_publication()
    predecessor = receipt.read_bytes()
    api.default_head["sha"] = "e" * 40
    create().prepare_publication(preserve_checkpoint=True)
    assert receipt.read_bytes() == predecessor
    assert not api.writes
    claim = receipt.with_name("prepared.json")
    claim.hardlink_to(receipt)
    create().publish(notes="Release notes")
    assert claim.read_bytes() == predecessor
    assert read_object(receipt)["acceptedSource"]["basis"] == "ancestor"
    assert read_object(receipt)["acceptedSource"]["commit"] == api.default_head["sha"]
