"""Plan-first application service shared by interactive and machine entry points."""

from __future__ import annotations

import hashlib
import logging
import sys
import threading
from collections.abc import Callable
from copy import deepcopy
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any, Literal, Protocol
from uuid import uuid4

from docwen_application.bundle_mapping import (
    BundleMappingError,
    build_bundle_draft,
    validate_physical_page_diagnostics,
)
from docwen_application.composed_capabilities import composed_capability_bindings
from docwen_application.controller import CancellationScopeConflictError
from docwen_application.conversion_capabilities import (
    CAPABILITY_BINDINGS,
    CAPABILITY_BY_ID,
    MARKDOWN_ANALYSIS_BINDINGS,
    CapabilityBinding,
)
from docwen_application.conversion_contracts import (
    DOCX_TO_MARKDOWN_CAPABILITY_ID,
    DOCX_VALIDATE_CAPABILITY_ID,
    MARKDOWN_ANALYZE_CAPABILITY_ID,
    MARKDOWN_BOUND_TO_DOCX_CAPABILITY_ID,
    MARKDOWN_SOURCE_TO_DOCX_CAPABILITY_ID,
    MARKDOWN_TO_DOCX_CAPABILITY_ID,
    ConversionPlan,
    ConversionPlanRequest,
    ConversionServiceError,
    ConversionTaskOutcome,
    LocalInputHandle,
    MachineCapability,
)
from docwen_application.conversion_options import resolve_conversion_options
from docwen_application.conversion_requests import build_conversion_request
from docwen_application.conversion_routes import resolve_conversion_route_plan
from docwen_application.markdown_planning import analysis_artifact, analyze_request
from docwen_application.optimization_catalog import parse_optimization_catalog
from docwen_application.ports.markdown_analysis import MarkdownAnalysisPort
from docwen_application.ports.runtime import ArtifactBundleCommitPort, ConfigPort
from docwen_application.runtime_capability_catalog import RuntimeCapabilityCatalog
from docwen_core.cancellation import CancellationToken
from docwen_core.detection import FileAdmissionError, FileAdmissionPathError, inspect_file, require_source_identity
from docwen_core.errors import CancellationRequested
from docwen_core.markdown_analysis import MarkdownAnalysis
from docwen_core.models import (
    ArtifactBundleValidationError,
    ConversionDiagnostic,
    ConversionErrorInfo,
    ConversionRequest,
    ConversionResult,
    validate_artifact_bundle_draft,
)
from docwen_core.models.resolved_numbering import (
    MAX_RESOLVED_NUMBERING_RESOURCE_BYTES,
    ResolvedNumberingPortError,
    load_resolved_numbering_bytes,
)
from docwen_core.options.proofread import resolve_proofread_switches
from docwen_core.paths import filesystem_path

logger = logging.getLogger(__name__)

_HASH_CHUNK_BYTES = 1024 * 1024


class _ExecutionController(Protocol):
    @property
    def has_runtime(self) -> bool: ...

    def describe_runtime_capabilities(self) -> dict[str, Any]: ...

    def prepare_execution_cancellation(
        self, request: Any, *, batch: bool = False, on_reserved: Callable[[object], None] | None = None
    ) -> object: ...

    def release_execution_cancellation(self, task_id: str, reservation: object) -> None: ...

    def execute_single(self, request: Any) -> Any: ...

    def execute_aggregate(self, request: Any, action_name: str) -> Any: ...

    def cancel(self, task_id: str, *, reservation: object | None = None) -> None: ...


@dataclass(frozen=True, slots=True)
class _RuntimeCapabilityState:
    availability: Literal["available", "limited", "unavailable"]
    dependencies: tuple[dict[str, Any], ...] = ()
    limitations: tuple[dict[str, Any], ...] = ()


@dataclass(frozen=True, slots=True)
class _RuntimeDiscovery:
    error: dict[str, Any] | None = None
    bindings: tuple[CapabilityBinding, ...] = CAPABILITY_BINDINGS
    catalog: RuntimeCapabilityCatalog | None = None


@dataclass(slots=True)
class _PlanRecord:
    public: ConversionPlan
    request: ConversionPlanRequest
    binding: CapabilityBinding
    analysis_sha256: str | None
    runtime_state: _RuntimeCapabilityState


@dataclass(slots=True)
class _TaskRecord:
    request: ConversionRequest
    public_options: dict[str, Any]
    staging_root: str
    reservation: object
    binding: CapabilityBinding
    markdown_plan: _PlanRecord | None = None
    cancellation: CancellationToken | None = None
    state: str = "accepted"


class ConversionService:
    """Own capability discovery, immutable planning, execution, and cancellation."""

    def __init__(
        self,
        controller: _ExecutionController,
        bundle_committer: ArtifactBundleCommitPort,
        *,
        markdown_analysis: MarkdownAnalysisPort | None = None,
    ) -> None:
        self._controller = controller
        self._markdown_analysis = markdown_analysis
        self._bundle_committer = bundle_committer
        self._lock = threading.Lock()
        self._plans: dict[str, _PlanRecord] = {}
        # Keep the ID for session-wide replay and late cancellation, while allowing
        # terminal requests, effective options and reservations to be collected.
        self._tasks: dict[str, _TaskRecord | None] = {}

    def list_capabilities(self) -> tuple[MachineCapability, ...]:
        discovery = self._discover_runtime()
        capabilities: list[MachineCapability] = []
        for binding in discovery.bindings:
            state = self._runtime_capability_state(binding, discovery)
            capabilities.append(
                MachineCapability(
                    capability_id=binding.capability_id,
                    operation=binding.operation,
                    input_shape=binding.input_shape,
                    output_media_types=(binding.output_media_type,),
                    output_shape=binding.output_shape,
                    options_schema=deepcopy(binding.options_schema),
                    availability=state.availability,
                    dependencies=state.dependencies,
                    limitations=deepcopy((*binding.limitations, *state.limitations)),
                    optimization_id=binding.optimization_id,
                )
            )
        return tuple(capabilities)

    def plan(self, request: ConversionPlanRequest) -> ConversionPlan:
        request = deepcopy(request)
        binding, effective_options, analysis, state = self._validate_plan_request(request)
        plan = ConversionPlan(
            plan_id=f"plan.{uuid4().hex}",
            capability_id=request.capability_id,
            effective_options=effective_options,
            output_shape=binding.output_shape,
            limitations=deepcopy((*binding.limitations, *state.limitations)),
        )
        record = _PlanRecord(
            public=deepcopy(plan),
            request=request,
            binding=deepcopy(binding),
            analysis_sha256=analysis.sha256 if analysis is not None else None,
            runtime_state=state,
        )
        with self._lock:
            self._plans[plan.plan_id] = record
        return plan

    def accept(self, plan_id: str, task_id: str | None = None) -> str:
        with self._lock:
            record = self._plans.pop(plan_id, None)
        if record is None:
            raise ConversionServiceError(
                "conflict", "plan_not_found", f"plan is unknown or already consumed: {plan_id}"
            )

        task_id = task_id or f"task.{uuid4().hex}"
        self._validate_identifier(task_id, field_name="task_id")
        binding, effective_options, _, _ = self._validate_plan_request(
            record.request, expected_sha256=record.analysis_sha256, expected_state=record.runtime_state
        )
        if binding != record.binding:
            raise ConversionServiceError("conflict", "capability_changed", "capability changed after planning")
        if effective_options != record.public.effective_options:
            raise ConversionServiceError(
                "conflict",
                "plan_options_changed",
                "capability options changed after planning",
            )
        conversion_request = build_conversion_request(
            task_id,
            record.request,
            binding,
            effective_options,
            analysis_sha256=record.analysis_sha256,
        )
        captured: object | None = None

        def capture(reservation: object) -> None:
            # The controller has not published any aliases yet. Record the
            # release identity even if prepare is interrupted before returning.
            nonlocal captured
            captured = reservation

        with self._lock:
            if task_id in self._tasks:
                raise ConversionServiceError("conflict", "task_id_in_use", f"task id is already in use: {task_id}")
            task: _TaskRecord | None = None
            try:
                reservation = self._controller.prepare_execution_cancellation(
                    conversion_request, batch=False, on_reserved=capture
                )
                if captured is None or captured is not reservation:
                    raise ConversionServiceError(
                        "internal",
                        "invalid_cancellation_reservation",
                        "controller did not capture its exact reservation",
                    )
                task = _TaskRecord(
                    request=conversion_request,
                    public_options=dict(effective_options),
                    staging_root=record.request.output.staging_root,
                    reservation=reservation,
                    binding=binding,
                    markdown_plan=record if record.analysis_sha256 is not None else None,
                    cancellation=CancellationToken() if record.analysis_sha256 is not None else None,
                )
                self._tasks[task_id] = task
            except BaseException as error:
                if task is not None and self._tasks.get(task_id) is task:
                    self._tasks.pop(task_id)
                if captured is not None:
                    self._controller.release_execution_cancellation(task_id, captured)
                if isinstance(error, CancellationScopeConflictError):
                    raise ConversionServiceError(
                        "conflict", "task_id_in_use", f"task id is already in use: {task_id}"
                    ) from error
                raise
        return task_id

    def execute_accepted(self, task_id: str) -> ConversionTaskOutcome:
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                if task_id in self._tasks:
                    raise ConversionServiceError("conflict", "task_not_accepted", "task cannot execute from terminal")
                raise ConversionServiceError("conflict", "task_not_found", f"task is not accepted: {task_id}")
            if task.state != "accepted":
                raise ConversionServiceError("conflict", "task_not_accepted", f"task cannot execute from {task.state}")
            task.state = "running"

        try:
            try:
                if task.markdown_plan is not None:
                    raw_result = self._execute_markdown(task)
                else:
                    self._validate_execution_snapshot(task.request, task.staging_root)
                    if task.binding.input_cardinality == "many":
                        raw_result = self._controller.execute_aggregate(task.request, task.binding.action_name)
                    else:
                        raw_result = self._controller.execute_single(task.request)
            except FileAdmissionError as exc:
                raise ConversionServiceError("invalid_request", exc.error_type, str(exc)) from exc
            except FileAdmissionPathError as exc:
                raise ConversionServiceError("security", exc.error_type, str(exc)) from exc
            if not isinstance(raw_result, ConversionResult):
                raise ConversionServiceError(
                    "internal",
                    "invalid_runtime_result",
                    "runtime returned an unsupported result type",
                )
            outcome = self._outcome_from_result(task, raw_result)
        finally:
            released = self._release_task(task_id, task.reservation)
        if released:
            return outcome
        warning = ConversionDiagnostic(
            level="warning",
            code="cancellation_release_failed",
            message="The task ended but its cancellation scope could not be released.",
        )
        return replace(outcome, diagnostics=(*outcome.diagnostics, warning))

    def _execute_markdown(self, task: _TaskRecord) -> ConversionResult:
        record = task.markdown_plan
        token = task.cancellation
        if record is None or token is None:
            raise ConversionServiceError("internal", "analysis_plan_missing", "Missing Markdown plan.")
        try:
            token.check()
            binding, effective, analysis, _ = self._validate_plan_request(
                record.request,
                expected_sha256=record.analysis_sha256,
                expected_state=record.runtime_state,
                cancellation_check=token.check,
            )
            if analysis is None or binding != record.binding or effective != record.public.effective_options:
                raise ConversionServiceError(
                    "conflict", "markdown_analysis_changed", "Markdown plan changed before execution."
                )
            token.check()
            if binding.capability_id == MARKDOWN_ANALYZE_CAPABILITY_ID:
                return analysis_artifact(task.request.request_id, Path(task.staging_root), analysis)
            return self._controller.execute_single(task.request)
        except CancellationRequested:
            return ConversionResult(
                task_id=task.request.request_id,
                success=False,
                error=ConversionErrorInfo(error_type="cancelled", message="Markdown task cancelled."),
            )

    def _release_task(self, task_id: str, reservation: object) -> bool:
        """Retire task identity even when controller cleanup fails."""
        try:
            self._controller.release_execution_cancellation(task_id, reservation)
        except Exception:
            # Preserve the original exception or already committed bundle.
            logger.warning("cancellation_release_failed")
            return False
        finally:
            with self._lock:
                self._tasks[task_id] = None
        return True

    def cancel(self, task_id: str) -> str:
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                return "already_terminal" if task_id in self._tasks else "not_found"
        if task.cancellation is not None:
            task.cancellation.cancel()
        self._controller.cancel(task_id, reservation=task.reservation)
        return "cancellation_requested"

    def _outcome_from_result(self, task: _TaskRecord, result: ConversionResult) -> ConversionTaskOutcome:
        if result.task_id != task.request.request_id:
            raise ConversionServiceError(
                "internal",
                "runtime_task_mismatch",
                "runtime result belongs to a different task",
            )
        try:
            outcome = self._validate_and_commit_result(task, result)
        except ConversionServiceError as exc:
            if not self._discard_result_artifacts(task.staging_root, result):
                exc.details["staging_cleanup_failed"] = True
            raise
        if outcome.bundle is not None or self._discard_result_artifacts(task.staging_root, result):
            return outcome
        warning = ConversionDiagnostic(
            level="warning",
            code="staging_cleanup_failed",
            message="The task ended but some temporary outputs could not be removed.",
        )
        return replace(outcome, diagnostics=(*outcome.diagnostics, warning))

    def _validate_and_commit_result(self, task: _TaskRecord, result: ConversionResult) -> ConversionTaskOutcome:
        if not result.success:
            bound_diagnostics = sorted(
                {diagnostic.artifact_id for diagnostic in result.diagnostics if diagnostic.artifact_id is not None}
            )
            if bound_diagnostics:
                raise ConversionServiceError(
                    "conversion_failed",
                    "dangling_diagnostic_artifact",
                    "failed or cancelled runtime result cannot bind diagnostics to output artifacts",
                    details={"artifact_ids": bound_diagnostics},
                )
            state: Literal["failed", "cancelled"] = (
                "cancelled" if result.error is not None and result.error.error_type == "cancelled" else "failed"
            )
            return ConversionTaskOutcome(
                task_id=result.task_id,
                state=state,
                bundle=None,
                diagnostics=tuple(result.diagnostics),
                metrics=result.metrics,
                error=result.error,
            )

        try:
            draft = build_bundle_draft(
                profile=task.binding.bundle_profile,
                output_media_type=task.binding.output_media_type,
                artifacts=result.artifacts,
            )
        except BundleMappingError as exc:
            raise ConversionServiceError(
                exc.category,
                exc.code,
                str(exc),
                details=exc.details,
            ) from exc
        try:
            validate_artifact_bundle_draft(draft)
        except ArtifactBundleValidationError as exc:
            raise ConversionServiceError(
                "conversion_failed",
                exc.code,
                str(exc),
            ) from exc
        artifact_ids = {artifact.artifact_id for artifact in draft.artifacts}
        dangling_diagnostics = sorted(
            {
                diagnostic.artifact_id
                for diagnostic in result.diagnostics
                if diagnostic.artifact_id is not None and diagnostic.artifact_id not in artifact_ids
            }
        )
        if dangling_diagnostics:
            raise ConversionServiceError(
                "conversion_failed",
                "dangling_diagnostic_artifact",
                "runtime diagnostic references an artifact outside the output bundle",
                details={"artifact_ids": dangling_diagnostics},
            )
        if task.binding.runtime_route_id == CAPABILITY_BY_ID[DOCX_TO_MARKDOWN_CAPABILITY_ID].runtime_route_id:
            expected_recognition = task.public_options.get("recognize_text")
            expected_resources = task.public_options.get("preserve_resources")
            expected_placement = task.public_options.get("ocr_placement")
            image_relations = [
                relation for relation in draft.relations if relation.type == "resource_of" and relation.role == "image"
            ]
            ocr_relations = [
                relation
                for relation in draft.relations
                if relation.type == "fragment_of" and relation.role == "ocr_text"
            ]
            invalid_public_contract = (
                not isinstance(expected_recognition, bool)
                or not isinstance(expected_resources, bool)
                or expected_placement not in {"image_md", "main_md"}
            )
            producer_drift = (not expected_resources and bool(image_relations)) or (
                (not expected_recognition or expected_placement == "main_md") and bool(ocr_relations)
            )
            if invalid_public_contract or producer_drift:
                raise ConversionServiceError(
                    "internal",
                    "document_fidelity_option_mismatch",
                    "DOCX producer artifacts do not match the accepted fidelity options",
                    details={
                        "image_resource_count": len(image_relations),
                        "ocr_fragment_count": len(ocr_relations),
                    },
                )
        if task.binding.bundle_profile == "physical_page_ocr":
            try:
                validate_physical_page_diagnostics(draft, result.diagnostics)
            except BundleMappingError as exc:
                raise ConversionServiceError(
                    exc.category,
                    exc.code,
                    str(exc),
                    details=exc.details,
                ) from exc
            preferred = [artifact for artifact in result.artifacts if artifact.is_primary]
            expected_ocr = task.public_options.get("recognize_text")
            expected_images = task.public_options.get("preserve_resources")
            if (
                len(preferred) != 1
                or not isinstance(expected_ocr, bool)
                or not isinstance(expected_images, bool)
                or preferred[0].metadata.get("ocr_enabled") is not expected_ocr
                or preferred[0].metadata.get("keep_images") is not expected_images
            ):
                raise ConversionServiceError(
                    "internal",
                    "physical_page_option_mismatch",
                    "physical-page producer modes do not match the accepted Machine options",
                )
        try:
            bundle = self._bundle_committer.commit(
                task_id=result.task_id,
                staging_root=task.staging_root,
                draft=draft,
            )
        except Exception as exc:
            logger.exception("Artifact Bundle commit rejected for task %s", result.task_id)
            raise ConversionServiceError(
                "security",
                "bundle_commit_failed",
                "runtime rejected the output bundle",
            ) from exc
        return ConversionTaskOutcome(
            task_id=result.task_id,
            state="completed",
            bundle=bundle,
            diagnostics=tuple(result.diagnostics),
            metrics=result.metrics,
        )

    def _discard_result_artifacts(self, staging_root: str, result: ConversionResult) -> bool:
        paths = [artifact.staging_path for artifact in result.artifacts]
        if not paths:
            return True
        try:
            self._bundle_committer.discard(staging_root=staging_root, artifact_paths=paths)
        except Exception:
            # The exception may include private staging paths.
            return False
        return True

    def _validate_plan_request(
        self,
        request: ConversionPlanRequest,
        *,
        expected_sha256: str | None = None,
        expected_state: _RuntimeCapabilityState | None = None,
        cancellation_check: Callable[[], None] | None = None,
    ) -> tuple[CapabilityBinding, dict[str, Any], MarkdownAnalysis | None, _RuntimeCapabilityState]:
        discovery = self._discover_runtime()
        binding = next((item for item in discovery.bindings if item.capability_id == request.capability_id), None)
        if binding is None:
            raise ConversionServiceError(
                "unsupported",
                "capability_not_found",
                f"unsupported capability: {request.capability_id}",
            )
        if not self._controller.has_runtime:
            raise ConversionServiceError("unavailable", "runtime_unavailable", "conversion runtime is unavailable")
        runtime_state = self._runtime_capability_state(binding, discovery)
        if runtime_state.availability == "unavailable":
            missing = [
                dependency["dependency_id"]
                for dependency in runtime_state.dependencies
                if dependency["required"] and not dependency["available"]
            ]
            raise ConversionServiceError(
                "unavailable",
                "capability_unavailable",
                f"capability is unavailable in the active runtime: {binding.capability_id}",
                details={"missing_required_dependencies": missing},
            )
        if expected_state is not None and runtime_state != expected_state:
            raise ConversionServiceError(
                "conflict", "capability_changed", "Runtime dependencies or limitations changed. Plan again."
            )
        input_ids = [handle.input_id for handle in request.inputs]
        if len(input_ids) != len(set(input_ids)):
            raise ConversionServiceError(
                "invalid_request",
                "duplicate_input_id",
                "task inputs must use unique input identifiers",
            )
        for handle in request.inputs:
            self._validate_input_logical_path(handle.logical_path)
        logical_paths = [handle.logical_path for handle in request.inputs]
        if len(logical_paths) != len(set(logical_paths)):
            raise ConversionServiceError(
                "invalid_request",
                "duplicate_input_logical_path",
                "task inputs must use unique logical paths",
            )
        binding.input_shape.validate(inputs=request.inputs)
        effective_options = resolve_conversion_options(request.options, binding)
        if binding.capability_id == DOCX_VALIDATE_CAPABILITY_ID:
            config_port: ConfigPort | None = getattr(self._controller, "config_port", None)
            try:
                engine = config_port.get("proofread.engine", {}) if config_port is not None else {}
            except RuntimeError as exc:
                raise ConversionServiceError(
                    "unavailable", "proofread_config_unavailable", "Cannot read a trusted proofreading configuration."
                ) from exc
            effective_options = resolve_proofread_switches({"proofread": {"engine": engine}}, effective_options)
            if not any(effective_options.values()):
                raise ConversionServiceError(
                    "invalid_request",
                    "proofread_no_rules_enabled",
                    "DOCX proofreading requires at least one enabled rule.",
                )
        elif (
            binding.capability_id in (MARKDOWN_SOURCE_TO_DOCX_CAPABILITY_ID, MARKDOWN_BOUND_TO_DOCX_CAPABILITY_ID)
            and "proofread" in effective_options
        ):
            # Omitted switches inherit configuration, so only four explicit
            # false values can prove that no validator is needed at admission.
            checks = effective_options["proofread"]
            all_disabled = len(checks) == 4 and all(value is False for value in checks.values())
            if not all_disabled:
                proofread_route = (
                    discovery.catalog.resolve_route(
                        detected_format="docx", workflow_category="document", action_name="validate", target="docx"
                    )
                    if discovery.catalog is not None
                    else None
                )
                if proofread_route is None or not proofread_route.available:
                    raise ConversionServiceError(
                        "unavailable",
                        "proofread_postprocess_unavailable",
                        "The active runtime cannot proofread the generated DOCX.",
                    )
        if request.output.staging_policy != "require_empty":
            raise ConversionServiceError(
                "invalid_request",
                "unsupported_staging_policy",
                "staging_policy must be require_empty",
            )
        analysis = None
        if binding.capability_id in (MARKDOWN_ANALYZE_CAPABILITY_ID, MARKDOWN_BOUND_TO_DOCX_CAPABILITY_ID):
            if self._markdown_analysis is None:
                raise ConversionServiceError("unavailable", "analysis_unavailable", "Markdown analysis is unavailable.")
            source = next(handle for handle in request.inputs if handle.role == "source")
            analysis = analyze_request(
                self._markdown_analysis,
                request,
                self._input_path(source),
                effective_options,
                expected_sha256=expected_sha256,
                cancellation_check=cancellation_check,
            )
        resolved = binding.capability_id == MARKDOWN_TO_DOCX_CAPABILITY_ID
        if resolved:
            for handle in request.inputs:
                if not 0 < handle.size_bytes <= MAX_RESOLVED_NUMBERING_RESOURCE_BYTES:
                    code = "resolved_document" if handle.role == "neutral_document" else "numbering_export_plan"
                    raise ConversionServiceError(
                        "invalid_request", f"docwen.{code}.invalid", "resolved numbering input must be 1 byte to 8 MiB"
                    )
        resources: dict[str, bytes] = {}
        for handle in request.inputs:
            if cancellation_check:
                cancellation_check()
            if resolved:
                resources[handle.role] = self._read_resolved_resource(handle)
            elif analysis is None or handle.role != "source":
                self._validate_input(
                    self._input_path(handle),
                    handle.size_bytes,
                    handle.sha256,
                    source_category=binding.input_category if handle.role == "source" else None,
                    media_type=handle.media_type,
                )
        if resolved:
            self._validate_resolved_numbering_inputs(resources["neutral_document"], resources["numbering_export_plan"])
        self._validate_empty_staging_root(request.output.staging_root)
        return binding, effective_options, analysis, runtime_state

    def _read_resolved_resource(self, handle: LocalInputHandle) -> bytes:
        """Validate exactly the bytes the parser consumes, without reopening the source."""
        path = self._input_path(handle)
        if not path.is_file():
            raise ConversionServiceError("invalid_request", "input_not_regular_file", "input must be a regular file")
        try:
            with path.open("rb") as stream:
                data = stream.read(handle.size_bytes + 1)
        except OSError as exc:
            raise ConversionServiceError("security", "input_unreadable", "input cannot be read") from exc
        if len(data) != handle.size_bytes or hashlib.sha256(data).hexdigest() != handle.sha256:
            raise ConversionServiceError(
                "invalid_request",
                "input_integrity_mismatch",
                "declared input size or sha256 does not match the local file",
            )
        return data

    @staticmethod
    def _validate_resolved_numbering_inputs(neutral_bytes: bytes, plan_bytes: bytes) -> None:
        try:
            load_resolved_numbering_bytes(neutral_bytes, plan_bytes)
        except ResolvedNumberingPortError as exc:
            category = (
                "unsupported"
                if exc.code == "docwen.numbering_export_plan.unsupported_materialization"
                else "invalid_request"
            )
            raise ConversionServiceError(category, exc.code, str(exc)) from exc

    def _discover_runtime(self) -> _RuntimeDiscovery:
        if not self._controller.has_runtime:
            return _RuntimeDiscovery(
                error={
                    "severity": "error",
                    "code": "runtime_unavailable",
                    "message": "The conversion runtime is not configured.",
                },
            )

        try:
            description = self._controller.describe_runtime_capabilities()
            optimizations = parse_optimization_catalog(description)
            bindings = composed_capability_bindings(optimizations)
            if self._markdown_analysis is not None and self._markdown_analysis.available:
                bindings += MARKDOWN_ANALYSIS_BINDINGS
        except Exception:
            return _RuntimeDiscovery(
                error={
                    "severity": "error",
                    "code": "runtime_discovery_failed",
                    "message": "The active runtime could not describe its capabilities.",
                },
            )
        return _RuntimeDiscovery(bindings=bindings, catalog=optimizations.runtime_catalog)

    @staticmethod
    def _runtime_capability_state(
        binding: CapabilityBinding,
        discovery: _RuntimeDiscovery,
    ) -> _RuntimeCapabilityState:
        if discovery.error is not None:
            return _RuntimeCapabilityState(
                availability="unavailable",
                limitations=(discovery.error,),
            )

        plan = (
            resolve_conversion_route_plan(
                discovery.catalog,
                source_format=binding.input_format,
                source_category=binding.input_category,
                target_format=binding.target_format,
                action_name=binding.action_name,
            )
            if discovery.catalog is not None
            else None
        )
        if plan is None or plan.final_route.id != binding.runtime_route_id:
            return _RuntimeCapabilityState(
                availability="unavailable",
                limitations=(
                    {
                        "severity": "error",
                        "code": "runtime_route_missing",
                        "message": f"The active runtime does not expose the complete route for {binding.capability_id}.",
                    },
                ),
            )

        assert discovery.catalog is not None
        routes = plan.routes

        required_ids = tuple(
            dict.fromkeys(
                (
                    *(item for route in routes for item in route.required_capabilities),
                    *binding.required_dependency_ids,
                )
            )
        )
        optional_ids = tuple(
            dict.fromkeys(item for route in routes for item in route.optional_capabilities if item not in required_ids)
        )
        if binding.dependency_ids:
            required_ids = tuple(item for item in required_ids if item in binding.dependency_ids)
            optional_ids = tuple(item for item in optional_ids if item in binding.dependency_ids)
        dependencies = tuple(
            {
                "dependency_id": dependency_id,
                "required": required,
                "available": discovery.catalog.gates.get(dependency_id, False),
            }
            for required, dependency_ids in (
                (True, required_ids),
                (False, optional_ids),
            )
            for dependency_id in dependency_ids
        )
        messages = [
            message
            for route in routes
            for message in route.limitations
            if binding.project_runtime_limitations and message.strip()
        ]
        # Narrow bindings can suppress general route guidance. Still disclose
        # missing optional dependencies that apply to this specific capability.
        missing_optional = [
            item["dependency_id"] for item in dependencies if not item["required"] and not item["available"]
        ]
        for dependency_id in missing_optional:
            message = f"optional_capability_unavailable:{dependency_id}"
            if message not in messages:
                messages.append(message)
        route_limitations = tuple(
            {"severity": "warning", "code": "runtime_route_limitation", "message": message} for message in messages
        )
        route_available = plan.available and not any(
            dependency["required"] and not dependency["available"] for dependency in dependencies
        )
        if not route_available:
            availability: Literal["available", "limited", "unavailable"] = "unavailable"
        elif missing_optional:
            availability = "limited"
        else:
            availability = "available"
        return _RuntimeCapabilityState(
            availability=availability,
            dependencies=dependencies,
            limitations=route_limitations,
        )

    def _validate_execution_snapshot(self, request: ConversionRequest, staging_root: str) -> None:
        for input_ref in request.input_refs:
            expected_sha = str(input_ref.metadata["machine_input_sha256"])
            expected_size = int(input_ref.metadata["machine_input_size_bytes"])
            path = filesystem_path(input_ref.path, force_extended=sys.platform == "win32")
            if self._path_traverses_link_or_junction(path):
                raise ConversionServiceError(
                    "security",
                    "input_is_link",
                    "input must not be a link or junction",
                )
            self._validate_input(
                path,
                expected_size,
                expected_sha,
                source_category=input_ref.category if input_ref.input_role == "source" else None,
                media_type=input_ref.media_type,
                executing=True,
            )
        self._validate_empty_staging_root(staging_root)

    def _input_path(self, handle: LocalInputHandle) -> Path:
        self._validate_identifier(handle.input_id, field_name="input_id")
        path = Path(handle.path)
        if not path.is_absolute():
            raise ConversionServiceError("invalid_request", "input_path_not_absolute", "input path must be absolute")
        io_path = filesystem_path(path, force_extended=sys.platform == "win32")
        if self._path_traverses_link_or_junction(io_path):
            raise ConversionServiceError(
                "security",
                "input_is_link",
                "input must not be a link or junction",
            )
        return io_path

    def _validate_input(
        self,
        path: Path,
        expected_size: int,
        expected_sha: str,
        *,
        source_category: str | None,
        media_type: str,
        executing: bool = False,
    ) -> None:
        if not path.is_file():
            raise ConversionServiceError(
                "invalid_request", "input_not_regular_file", "input must be an existing regular file"
            )
        inspection = None
        try:
            # Reject unexpected sizes before inspecting a potentially large file.
            size_bytes = path.stat().st_size
            sha256 = ""
            if size_bytes == expected_size:
                if source_category is None:
                    size_bytes, sha256 = self._file_integrity(path, expected_size)
                else:
                    # Verify the digest of this inspection, without a second read.
                    inspection = inspect_file(str(path))
                    size_bytes, sha256 = inspection.size_bytes, inspection.content_sha256
        except OSError as exc:
            raise ConversionServiceError("security", "input_unreadable", "input cannot be read") from exc
        if size_bytes != expected_size or sha256 != expected_sha:
            if executing:
                raise ConversionServiceError(
                    "conflict", "input_changed_after_plan", "input content changed after planning"
                )
            raise ConversionServiceError(
                "invalid_request",
                "input_integrity_mismatch",
                "declared input size or sha256 does not match the local file",
            )
        if inspection is not None and source_category is not None:
            try:
                require_source_identity(inspection, category=source_category, media_type=media_type)
            except FileAdmissionError as exc:
                raise ConversionServiceError("invalid_request", exc.error_type, str(exc)) from exc

    @staticmethod
    def _validate_input_logical_path(logical_path: str) -> None:
        segments = logical_path.split("/")
        if (
            not logical_path
            or len(logical_path) > 1024
            or logical_path.startswith("/")
            or "\\" in logical_path
            or "\x00" in logical_path
            or ":" in segments[0]
            or any(segment in {"", ".", ".."} for segment in segments)
        ):
            raise ConversionServiceError(
                "invalid_request",
                "invalid_input_logical_path",
                "input logical_path must be a normalized relative POSIX path",
            )

    @classmethod
    def _validate_empty_staging_root(cls, staging_root: str) -> None:
        path = Path(staging_root)
        if not path.is_absolute():
            raise ConversionServiceError(
                "invalid_request",
                "staging_root_not_absolute",
                "staging root must be absolute",
            )
        io_path = filesystem_path(path, force_extended=sys.platform == "win32")
        if cls._is_link_or_junction(io_path):
            raise ConversionServiceError(
                "security",
                "staging_root_is_link",
                "staging root must not be a link or junction",
            )
        try:
            if not io_path.is_dir():
                raise ConversionServiceError(
                    "invalid_request",
                    "staging_root_not_directory",
                    "staging root must be an existing directory",
                )
            if next(io_path.iterdir(), None) is not None:
                raise ConversionServiceError(
                    "conflict",
                    "staging_root_not_empty",
                    "staging root must be empty",
                )
        except OSError as exc:
            raise ConversionServiceError(
                "security",
                "staging_root_unreadable",
                "staging root cannot be inspected",
            ) from exc

    @staticmethod
    def _validate_identifier(value: str, *, field_name: str) -> None:
        if not value or len(value) > 128 or not value[0].isalnum():
            raise ConversionServiceError(
                "invalid_request",
                "invalid_identifier",
                f"{field_name} is not a valid identifier",
            )
        if any(not (character.isascii() and (character.isalnum() or character in "._:-")) for character in value):
            raise ConversionServiceError(
                "invalid_request",
                "invalid_identifier",
                f"{field_name} is not a valid identifier",
            )

    @staticmethod
    def _is_link_or_junction(path: Path) -> bool:
        if path.is_symlink():
            return True
        is_junction = getattr(path, "is_junction", None)
        return bool(is_junction()) if callable(is_junction) else False

    @classmethod
    def _path_traverses_link_or_junction(cls, path: Path) -> bool:
        current = path
        while True:
            if cls._is_link_or_junction(current):
                return True
            parent = current.parent
            if parent == current:
                return False
            current = parent

    @staticmethod
    def _file_integrity(path: Path, expected_size: int) -> tuple[int, str]:
        digest = hashlib.sha256()
        size_bytes = 0
        with path.open("rb") as stream:
            while size_bytes <= expected_size and (
                chunk := stream.read(min(_HASH_CHUNK_BYTES, expected_size + 1 - size_bytes))
            ):
                size_bytes += len(chunk)
                digest.update(chunk)
        return size_bytes, digest.hexdigest()


__all__ = ["ConversionService"]
