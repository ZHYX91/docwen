"""The application verifies the entire projection before opening linked resources."""

import errno
from contextlib import contextmanager
from dataclasses import replace
from hashlib import sha256
from pathlib import Path

import pytest

from docwen_application.conversion_contracts import (
    MARKDOWN_ANALYZE_CAPABILITY_ID as ANALYZE,
)
from docwen_application.conversion_contracts import (
    MARKDOWN_BOUND_TO_DOCX_CAPABILITY_ID as BOUND,
)
from docwen_application.conversion_contracts import (
    MARKDOWN_RESOURCE_REQUESTS_MEDIA_TYPE,
    ConversionServiceError,
    LocalInputHandle,
)
from docwen_application.conversion_service import ConversionService
from docwen_core.markdown_analysis import (
    BINDING_SCHEMA,
    Consumption,
    ResourceOccurrence,
    build_analysis,
    resolve_input_extensions,
)
from docwen_core.models.result import DiagnosticRange

from ._conversion_service_support import _Committer, _Controller, _request

pytestmark = pytest.mark.contract

_TEMPLATE = "template.docx." + "1" * 64


class _Projection:
    available = True
    template_hash = "2" * 64
    policy_hash = "3" * 64
    headings = False
    image = True
    last = None

    def analyze(self, source, *, options, cancellation_check=None):
        assert "proofread" not in options and "resource_bindings" not in options
        if cancellation_check:
            cancellation_check()
        occurrences = []
        if self.image:
            occurrences.append(
                ResourceOccurrence("s1", "image", "inline", DiagnosticRange(0, 11), DiagnosticRange(5, 10), "a.png")
            )
        self.last = build_analysis(
            source,
            extensions=resolve_input_extensions(
                options["markdown_extensions"],
                {"conversion.markdown_extensions.input": {"extended_headings": self.headings}},
            ),
            consumption=Consumption(options["template_name"], self.template_hash, self.policy_hash),
            occurrences=occurrences,
        )
        return self.last


def _setup(tmp_path):
    source = tmp_path / "note.md"
    source.write_bytes(b"![a](a.png)")
    staging = tmp_path / "analysis"
    staging.mkdir()
    ctrl = _Controller()
    port = _Projection()
    service = ConversionService(ctrl, _Committer(), markdown_analysis=port)
    request = _request(
        source,
        staging,
        capability_id=ANALYZE,
        options={
            "template_name": _TEMPLATE,
            "markdown_extensions": {"input": {"typed_endnotes": True}},
            "source_segments": [
                {"id": "s1", "range": {"start": 0, "end": 11}, "sha256": sha256(source.read_bytes()).hexdigest()}
            ],
        },
    )
    return service, ctrl, port, request


def _bound(tmp_path, service, port, request):
    service.plan(request)
    staging = tmp_path / "export"
    staging.mkdir()
    path = tmp_path / "image.png"
    path.write_bytes(b"image")
    resource = LocalInputHandle(
        "image", str(path), "image/png", 5, sha256(b"image").hexdigest(), "resource", "linked_resource", "a.png"
    )
    return replace(
        request,
        capability_id=BOUND,
        inputs=(resource, *request.inputs),
        output=replace(request.output, staging_root=str(staging)),
        options={
            **request.options,
            "resource_bindings": {
                "schema": BINDING_SCHEMA,
                "analysis_sha256": port.last.sha256,
                "source": port.last.source.to_dict(),
                "items": [{"id": "r1", "input_id": "image"}],
            },
        },
    )


def test_new_operations_require_the_installed_pair(tmp_path):
    service, ctrl, port, request = _setup(tmp_path)
    base = ConversionService(ctrl, _Committer()).list_capabilities()
    assert service.list_capabilities()[:-2] == base
    analyze, bound = service.list_capabilities()[-2:]
    assert (analyze.capability_id, analyze.operation, analyze.output_media_types) == (
        ANALYZE,
        "inspect",
        (MARKDOWN_RESOURCE_REQUESTS_MEDIA_TYPE,),
    )
    assert bound.capability_id == BOUND and bound.input_shape.slots[1].max_items == 255
    assert bound.options_schema["required"] == [
        "markdown_extensions",
        "source_segments",
        "template_name",
        "resource_bindings",
    ]
    assert "markdown_resource_bindings" not in bound.options_schema["properties"]
    assert "proofread" not in analyze.options_schema["properties"]
    port.available = False
    assert service.list_capabilities() == base
    with pytest.raises(ConversionServiceError) as err:
        service.plan(request)
    assert err.value.code == "capability_not_found"


def test_analysis_commits_only_canonical_private_json(tmp_path):
    service, ctrl, port, request = _setup(tmp_path)
    plan = service.plan(request)
    assert plan.effective_options["markdown_extensions"]["input"] == {
        "typed_endnotes": True,
        "structural_tables": False,
        "captions_references": False,
        "extended_headings": False,
    }
    assert list(Path(request.output.staging_root).iterdir()) == []
    request.options["markdown_extensions"]["input"]["typed_endnotes"] = False
    plan.effective_options["markdown_extensions"]["input"].clear()
    outcome = service.execute_accepted(service.accept(plan.plan_id))
    assert outcome.state == "completed" and outcome.bundle is not None and not ctrl.requests
    (artifact,) = outcome.bundle.artifacts
    assert port.last is not None
    assert artifact.media_type == MARKDOWN_RESOURCE_REQUESTS_MEDIA_TYPE
    assert artifact.sha256 == port.last.sha256
    assert (Path(request.output.staging_root) / artifact.locator).read_bytes() == port.last.to_bytes()
    assert port.last.extensions.typed_endnotes


def test_valid_binding_preserves_original_sparse_declarations_and_routes_source_first(tmp_path):
    service, ctrl, port, request = _setup(tmp_path)
    bound = _bound(tmp_path, service, port, request)
    plan = service.plan(bound)
    outcome = service.execute_accepted(service.accept(plan.plan_id))
    assert outcome.state == "completed"
    source, resource = ctrl.requests[0].input_refs
    assert source.input_role == "source" and resource.input_role == "linked_resource"
    assert source.metadata["markdown_analysis_options"] == request.options
    assert source.metadata["markdown_analysis_sha256"] == bound.options["resource_bindings"]["analysis_sha256"]
    assert "markdown_analysis_sha256" not in resource.metadata
    assert ctrl.requests[0].options == plan.effective_options


@pytest.mark.parametrize("phase", ["plan", "accept", "execute"])
@pytest.mark.parametrize(
    "attribute,value", [("template_hash", "4" * 64), ("policy_hash", "5" * 64), ("headings", True), ("image", False)]
)
def test_missing_attachment_is_never_consulted_when_projection_drifted(tmp_path, phase, attribute, value):
    service, ctrl, port, request = _setup(tmp_path)
    bound = _bound(tmp_path, service, port, request)
    if phase != "plan":
        plan = service.plan(bound)
    if phase == "execute":
        task_id = service.accept(plan.plan_id)
    Path(bound.inputs[0].path).unlink()
    setattr(port, attribute, value)
    with pytest.raises(ConversionServiceError) as err:
        if phase == "plan":
            service.plan(bound)
        elif phase == "accept":
            service.accept(plan.plan_id)
        else:
            service.execute_accepted(task_id)
    assert err.value.code in {"analysis_digest_mismatch", "markdown_analysis_changed"}
    assert not ctrl.requests


@pytest.mark.parametrize(
    "bad",
    [
        {"template_name": "private path"},
        {"markdown_extensions": {"input": {}, "output": {}}},
        {"source_segments": []},
        {"source_segments": [{"id": "s1", "range": {"start": False, "end": 11}, "sha256": "0" * 64}]},
        {"markdown_resource_bindings": {}},
        {"resource_bindings": {}},
        {"proofread": {}},
    ],
)
def test_invalid_shared_schema_never_invokes_projection(tmp_path, bad):
    service, _, port, request = _setup(tmp_path)
    with pytest.raises(ConversionServiceError):
        service.plan(replace(request, options=request.options | bad))
    assert port.last is None


@pytest.mark.parametrize(
    "item",
    [
        {"id": "r1", "href": "https://example.com"},
        {"id": "r2", "input_id": "image"},
        {"id": "r1", "input_id": "other"},
        {"id": "r1", "status": "literal"},
        {"id": "r1", "input_id": "image", "status": "literal"},
    ],
)
def test_wrong_binding_cannot_read_validly_declared_resource(tmp_path, item, monkeypatch):
    service, _, port, request = _setup(tmp_path)
    bound = _bound(tmp_path, service, port, request)
    bound.options["resource_bindings"]["items"] = [item]

    def reject_early_open(*args, **kwargs):
        pytest.fail("linked input opened before binding verification")

    monkeypatch.setattr(service, "_validate_input", reject_early_open)
    with pytest.raises(ConversionServiceError):
        service.plan(bound)


def test_resource_integrity_is_rechecked_before_running_the_writer(tmp_path):
    service, ctrl, port, request = _setup(tmp_path)
    bound = _bound(tmp_path, service, port, request)
    task = service.accept(service.plan(bound).plan_id)
    Path(bound.inputs[0].path).write_bytes(b"other")
    with pytest.raises(ConversionServiceError) as err:
        service.execute_accepted(task)
    assert err.value.code == "input_integrity_mismatch" and not ctrl.requests


def test_cancelled_analysis_never_stages_or_dispatches(tmp_path):
    service, ctrl, _, request = _setup(tmp_path)
    task = service.accept(service.plan(request).plan_id)
    assert service.cancel(task) == "cancellation_requested"
    assert service.execute_accepted(task).state == "cancelled"
    assert service.cancel(task) == "already_terminal"
    assert not list(Path(request.output.staging_root).iterdir()) and not ctrl.requests


def test_cross_segment_failure_reports_only_authenticated_intervals(tmp_path, monkeypatch):
    from docwen_core.markdown_analysis import MarkdownAnalysisError

    service, _, port, request = _setup(tmp_path)
    source = Path(request.inputs[0].path)
    source.write_bytes(b"^same\n\n^same")
    segments = [
        {"id": f"s{i + 1}", "range": {"start": start, "end": start + 5}, "sha256": sha256(b"^same").hexdigest()}
        for i, start in enumerate((0, 7))
    ]
    request = replace(
        request,
        inputs=(replace(request.inputs[0], sha256=sha256(source.read_bytes()).hexdigest(), size_bytes=12),),
        options=request.options | {"source_segments": segments},
    )

    class Collision(MarkdownAnalysisError):
        locations = (("s1", 0, 5), ("s2", 7, 12))

    def reject(*args, **kwargs):
        raise Collision("segment_duplicate_source_id")

    monkeypatch.setattr(port, "analyze", reject)
    with pytest.raises(ConversionServiceError) as err:
        service.plan(request)
    assert err.value.details["locations"] == [{"segment_id": v["id"], "range": v["range"]} for v in segments]
    assert err.value.details["source"]["sha256"] == request.inputs[0].sha256
    assert "^same" not in str(err.value.to_dict())
    monkeypatch.setattr(Collision, "locations", (("s2", 0, 5), ("s1", 7, 12)))
    with pytest.raises(ConversionServiceError) as err:
        service.plan(request)
    assert err.value.details == {}


def test_cancel_during_projection_does_not_commit_partial_result(tmp_path, monkeypatch):
    service, ctrl, port, request = _setup(tmp_path)
    task = service.accept(service.plan(request).plan_id)
    original = port.analyze

    def cancel_and_continue(*args, **kwargs):
        service.cancel(task)
        return original(*args, **kwargs)

    monkeypatch.setattr(port, "analyze", cancel_and_continue)
    assert service.execute_accepted(task).state == "cancelled"
    assert not ctrl.requests and not list(Path(request.output.staging_root).iterdir())


def test_analysis_rejects_empty_binding_with_unused_input_without_opening_it(tmp_path):
    service, _, port, request = _setup(tmp_path)
    port.image = False
    bound = _bound(tmp_path, service, port, request)
    bound.options["resource_bindings"]["items"] = []
    Path(bound.inputs[0].path).unlink()
    with pytest.raises(ConversionServiceError) as err:
        service.plan(bound)
    assert err.value.code == "unused_linked_input"


@pytest.mark.parametrize("failure", ["write", "close", "short", "locked", "replaced", "exists"])
def test_analysis_staging_failure_respects_file_ownership(tmp_path, monkeypatch, failure):
    service, _, port, request = _setup(tmp_path)
    task = service.accept(service.plan(request).plan_id)
    output = Path(request.output.staging_root) / "markdown-resource-requests.json"
    original_open = Path.open
    original_unlink = Path.unlink

    @contextmanager
    def fail_output(path, mode="r", *args, **kwargs):
        if path != output or mode != "xb":
            with original_open(path, mode, *args, **kwargs) as stream:
                yield stream
            return
        if failure == "exists":
            path.write_bytes(b"other")
        with original_open(path, mode, *args, **kwargs) as stream:
            write = stream.write

            def partial(data):
                count = write(data[:4])
                if failure == "short":
                    return count
                raise OSError(errno.ENOSPC, str(path))

            if failure in {"write", "short", "locked"}:
                patch.setattr(stream, "write", partial)
            yield stream
        if failure == "replaced":
            other = tmp_path / "other.json"
            other.write_bytes(b"other")
            other.replace(path)
        raise OSError(errno.EIO, str(path))

    def deny_cleanup(path, *args, **kwargs):
        if path == output:
            raise PermissionError(str(path))
        return original_unlink(path, *args, **kwargs)

    with monkeypatch.context() as patch:
        patch.setattr(Path, "open", fail_output)
        if failure == "locked":
            patch.setattr(Path, "unlink", deny_cleanup)
        with pytest.raises(ConversionServiceError) as err:
            service.execute_accepted(task)

    assert err.value.code == "analysis_output_failed"
    assert err.value.details == ({"staging_cleanup_failed": True} if failure in {"locked", "replaced"} else {})
    assert port.last is not None
    assert str(output) not in repr(err.value.to_dict())
    if failure in {"exists", "replaced"}:
        assert output.read_bytes() == b"other"
    elif failure == "locked":
        assert output.read_bytes() == port.last.to_bytes()[:4]
    else:
        assert not list(output.parent.iterdir())
        retry = service.execute_accepted(service.accept(service.plan(request).plan_id))
        assert retry.state == "completed" and output.read_bytes() == port.last.to_bytes()
