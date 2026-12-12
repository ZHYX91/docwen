"""Application-facing execution service for protocol 3 domain commands.

Public command modules normalize their explicit command trees into one
application request shape here. Runtime action identifiers remain internal and
are never accepted as compatibility aliases at the parser boundary.
"""

from __future__ import annotations

import argparse
import os
import sys
from typing import Any

from docwen_application.controller import CapabilityUnavailableError
from docwen_application.conversion_routes import available_conversion_routes, resolve_conversion_route_plan
from docwen_application.execution_outcomes import stopped_result
from docwen_application.runtime_capability_catalog import RuntimeCapabilityCatalog, RuntimeRoute
from docwen_cli.batch_execution import execute_batch_requests
from docwen_cli.capabilities import normalize_target_format, runtime_route_catalog
from docwen_cli.commands import execution_request
from docwen_cli.commands.execution_errors import (
    print_invalid_input as _print_invalid_input,
)
from docwen_cli.commands.execution_errors import (
    print_unavailable as _print_unavailable,
)
from docwen_cli.commands.execution_options import build_execution_options, validate_execution_options
from docwen_cli.execution_deadline import Deadline, ExecutionDeadline, NoopDeadline, timeout_result
from docwen_cli.exit_codes import ExitCode, exit_code_from_error_code
from docwen_cli.file_admission_i18n import (
    detected_format_acceptance_hint,
    render_file_inspection_message,
    render_file_inspection_warning,
)
from docwen_cli.i18n import cli_t
from docwen_cli.utils import (
    create_progress_callback,
    expand_paths,
    validate_files,
)
from docwen_core.detection import admission_error_type, inspect_file
from docwen_core.errors import DocWenError
from docwen_core.models.file_inspection import FileInspection
from docwen_core.models.request import ConversionRequest, FileRef
from docwen_core.models.result import ConversionErrorInfo, ConversionResult

# ── Execution through application layer ────────────────────────────


def _resolve_runtime_routes(
    catalog: RuntimeCapabilityCatalog,
    *,
    files: list[str],
    inspections: dict[str, FileInspection],
    action: str,
    target_format: str,
    batch_failures: dict[str, ConversionResult] | None = None,
    continue_on_error: bool = False,
) -> dict[str, RuntimeRoute]:
    """Keep route failures local to an explicit batch item, before scheduling."""
    resolved: dict[str, RuntimeRoute] = {}
    stopped = False
    for index, path in enumerate(files):
        if stopped:
            assert batch_failures is not None
            batch_failures[path] = stopped_result(f"batch-route-{index}", reason="previous_failure")
            continue
        inspection = _inspection_for(path, inspections)
        try:
            resolved[path] = _resolve_runtime_route(catalog, inspection, action, target_format)
        except (CapabilityUnavailableError, ValueError) as exc:
            if batch_failures is None:
                raise
            code = "capability_unavailable" if isinstance(exc, CapabilityUnavailableError) else "invalid_input"
            batch_failures[path] = ConversionResult(
                task_id=f"batch-route-{index}",
                success=False,
                error=ConversionErrorInfo(error_type=code, message=str(exc)),
            )
            stopped = not continue_on_error
    return resolved


def _resolve_runtime_route(
    catalog: RuntimeCapabilityCatalog, inspection: FileInspection, action: str, target_format: str
) -> RuntimeRoute:
    if action and not target_format:
        route = catalog.resolve_action_route(
            detected_format=inspection.detected_format,
            workflow_category=inspection.workflow_category,
            action_name=action,
        )
        if route is None:
            candidates = [
                candidate
                for candidate in available_conversion_routes(
                    catalog, inspection.detected_format, inspection.workflow_category
                )
                if candidate.action_name == action
            ]
            if len(candidates) == 1:
                route = candidates[0]
    else:
        if not target_format:
            raise ValueError("Conversion target must be explicit.")
        route = None
    resolved_target = target_format or (route.target if route is not None else "")
    plan = (
        resolve_conversion_route_plan(
            catalog,
            source_format=inspection.detected_format,
            source_category=inspection.workflow_category,
            action_name=action,
            target_format=resolved_target,
        )
        if resolved_target
        else None
    )
    route = plan.final_route if plan is not None else None
    if route is None:
        requested_operation = "action" if action else "conversion"
        valid_targets = sorted(
            {
                candidate.target
                for candidate in available_conversion_routes(
                    catalog,
                    inspection.detected_format,
                    inspection.workflow_category,
                )
                if candidate.available
                and candidate.operation == requested_operation
                and candidate.action_name == action
            }
        )
        target_hint = f" Available targets: {', '.join(valid_targets)}." if valid_targets else ""
        requested_target = target_format or "<runtime-owned>"
        raise ValueError(
            "No canonical runtime route for "
            f"{inspection.detected_format} -> {requested_target} (action={action!r})."
            f"{target_hint}"
        )
    if plan is not None and not plan.available:
        unavailable = next(step for step in plan.routes if not step.available)
        raise CapabilityUnavailableError(f"Runtime route is unavailable: {unavailable.id} ({unavailable.state}).")
    return route


def execute_convert(
    args: argparse.Namespace,
    controller: Any | None = None,
) -> int:
    """Execute a normalized protocol 3 domain command.

    Args:
        args: Parsed argparse namespace.
        controller: ``ApplicationController`` instance (conversion always
            needs a controller).

    Returns:
        Exit code.
    """
    # Resolve action from --action flag; default to "" (standard conversion).
    action = execution_request.resolve_cli_action(args)

    # Conversion targets are explicit. Named-action targets are resolved from
    # the canonical Runtime route after content admission.
    target_format = normalize_target_format(getattr(args, "to", ""))
    if target_format:
        args.to = target_format

    # Resolve files — handle both "files" (list) and "file" (single) args
    raw_files: list[str] = []
    if hasattr(args, "files") and args.files:
        raw_files = list(args.files)
    elif hasattr(args, "file") and args.file:
        raw_files = [str(args.file)]
    frozen = getattr(args, "_docwen_expanded_inputs", None)
    if frozen is None:
        frozen = tuple(expand_paths(raw_files))
        args._docwen_expanded_inputs = frozen
    files = list(frozen)

    if not files:
        return _print_invalid_input(
            action,
            args,
            cli_t("cli.messages.error_file_not_found"),
        )

    inspections: dict[str, FileInspection] = {}
    valid_files, invalid_files, admission_messages = validate_files(
        files,
        use_detected_format=bool(getattr(args, "use_detected_format", False)),
        inspection_cache=inspections,
    )

    aggregate = execution_request.public_command(args).startswith("merge ")
    if invalid_files and aggregate:
        return _print_invalid_input(
            action,
            args,
            "Aggregate operations require every requested input to be admitted."
            if getattr(args, "json", False)
            else cli_t("cli.messages.need_input"),
            details={"invalid_inputs": [{"path": file_path, "reason": reason} for file_path, reason in invalid_files]},
        )

    # Human mode may summarize invalid inputs. Machine mode carries the same
    # information in its typed result and must not emit a second stream.
    if invalid_files and not getattr(args, "quiet", False) and not getattr(args, "json", False):
        out = sys.stdout
        print(
            cli_t("cli.messages.warning_invalid_files", count=len(invalid_files)),
            file=out,
        )
        for file, reason in invalid_files:
            print(f"  - {file}: {reason}", file=out)
            if (
                getattr(args, "batch", False)
                and (inspection := inspections.get(file))
                and inspection.requires_explicit_acceptance
            ):
                print(f"    {detected_format_acceptance_hint()}", file=out)

    if admission_messages and not getattr(args, "quiet", False) and not getattr(args, "json", False):
        for file, message in admission_messages:
            print(f"{cli_t('cli.result.warning')}: {file}: {message}", file=sys.stderr)

    explicit_batch = bool(getattr(args, "batch", False))
    is_batch = len(files) > 1 or explicit_batch
    continue_on_error = bool(getattr(args, "continue_on_error", False))
    preflight: dict[str, ConversionResult] = {}
    if is_batch and invalid_files and not getattr(args, "dry_run", False):
        # Admission has already inspected every input. Keep all known failures,
        # but only plan the eligible prefix before touching routes or workers.
        rejected = dict(invalid_files)
        for index, path in enumerate(files):
            if path in rejected:
                preflight[path] = _invalid_file_result(index, rejected[path], inspections.get(path))
            elif preflight and explicit_batch and not continue_on_error:
                preflight[path] = stopped_result(f"batch-{index}", reason="previous_failure")
        valid_files = [path for path in valid_files if path not in preflight]
        if not valid_files:
            return _present_batch(args, files, [preflight[path] for path in files], inspections)

    if not valid_files:
        inspection = inspections.get(os.path.abspath(files[0])) if len(files) == 1 else None
        if inspection is not None:
            return _print_invalid_input(
                action,
                args,
                render_file_inspection_message(inspection),
                input_file=inspection.file_path,
                error_code=_admission_error_code(inspection),
                details={"file": inspection.file_path, "admission": inspection.to_dict()},
                hint=(detected_format_acceptance_hint() if inspection.requires_explicit_acceptance else None),
            )
        return _print_invalid_input(
            action,
            args,
            cli_t("cli.messages.error_no_valid_files"),
        )

    try:
        validate_execution_options(args)
    except ValueError as e:
        return _print_invalid_input(action, args, str(e))

    if controller is None or not getattr(controller, "has_runtime", False):
        return _print_unavailable(action, args, "Runtime 未初始化，无法解析或执行转换")
    try:
        route_catalog = runtime_route_catalog(controller)
        routes_by_file = _resolve_runtime_routes(
            route_catalog,
            files=valid_files,
            inspections=inspections,
            action=action,
            target_format=target_format,
            batch_failures=preflight if explicit_batch and not getattr(args, "dry_run", False) else None,
            continue_on_error=continue_on_error,
        )
        if not routes_by_file and preflight:
            return _present_batch(args, files, [preflight[path] for path in files], inspections)
    except ValueError as exc:
        return _print_invalid_input(action, args, str(exc))
    except CapabilityUnavailableError as exc:
        return _print_invalid_input(action, args, str(exc), error_code="capability_unavailable")

    common_route_options = set.intersection(*(set(route.options) for route in routes_by_file.values()))
    try:
        options = build_execution_options(
            args,
            route_options=common_route_options,
        )
        needs_ocr_language = bool(getattr(args, "ocr", False)) and any(
            "ocr_language" in route.options for route in routes_by_file.values()
        )
        configured_ocr_language = execution_request.configured_ocr_language(controller) if needs_ocr_language else None
    except ValueError as exc:
        return _print_invalid_input(action, args, str(exc))
    except CapabilityUnavailableError as exc:
        return _print_invalid_input(action, args, str(exc), error_code="capability_unavailable")

    # ── dry-run path ─────────────────────────────────────────────
    dry_run = bool(getattr(args, "dry_run", False))
    if dry_run and not aggregate:
        if len(files) != 1:
            return _print_invalid_input(
                action,
                args,
                "--dry-run 当前仅支持单文件请求"
                if getattr(args, "json", False)
                else cli_t("cli.messages.single_dry_run"),
                input_file=valid_files[0] if valid_files else "",
            )
        try:
            return _execute_dry_run(
                action,
                valid_files[0],
                target_format,
                options,
                args,
                inspection=_inspection_for(valid_files[0], inspections),
                route=routes_by_file[valid_files[0]],
                configured_ocr_language=configured_ocr_language,
            )
        except ValueError as exc:
            return _print_invalid_input(action, args, str(exc))

    # ── Convert path ─────────────────────────────────────────────
    json_mode = bool(getattr(args, "json", False))
    include_timing = bool(getattr(args, "timing", False))
    jobs = max(1, int(getattr(args, "jobs", 1) or 1))

    progress_cb = create_progress_callback(
        quiet=getattr(args, "quiet", False),
        verbose=getattr(args, "verbose", False),
        json_mode=json_mode,
    )
    deadline = ExecutionDeadline(controller, float(getattr(args, "timeout", 600)))
    if not dry_run:
        deadline.start()

    try:
        # ── Aggregate path (merge-* actions: many-to-one) ──────────
        if aggregate:
            return _execute_aggregate(
                controller,
                action,
                valid_files,
                target_format,
                options,
                args,
                json_mode=json_mode,
                include_timing=include_timing,
                progress_cb=progress_cb,
                deadline=deadline,
                inspections=inspections,
                routes_by_file=routes_by_file,
                configured_ocr_language=configured_ocr_language,
            )

        if not is_batch:
            return _execute_single(
                controller,
                action,
                valid_files[0],
                target_format,
                options,
                args,
                json_mode=json_mode,
                include_timing=include_timing,
                progress_cb=progress_cb,
                deadline=deadline,
                inspection=_inspection_for(valid_files[0], inspections),
                route=routes_by_file[valid_files[0]],
                configured_ocr_language=configured_ocr_language,
            )
        else:
            return _execute_batch(
                controller,
                files,
                options,
                args,
                continue_on_error=continue_on_error,
                max_workers=jobs,
                progress_cb=progress_cb,
                preflight=preflight,
                deadline=deadline,
                inspections=inspections,
                routes_by_file=routes_by_file,
                configured_ocr_language=configured_ocr_language,
            )
    except ValueError as exc:
        return _print_invalid_input(action, args, str(exc))
    except KeyboardInterrupt:
        if json_mode:
            from docwen_cli.presenters.json_presenter import JsonPresenter

            presenter = JsonPresenter(include_timing=include_timing)
            presenter.present_error(
                execution_request.public_command(args), "用户中断", error_code="operation_cancelled"
            )
        else:
            print(f"{cli_t('cli.messages.error_prefix')}: {cli_t('cli.messages.program_interrupted')}", file=sys.stderr)
        return int(ExitCode.CANCELLED)
    finally:
        deadline.close()


# ── Internal helpers ───────────────────────────────────────────────


def _inspection_for(file_path: str, inspections: dict[str, FileInspection]) -> FileInspection:
    key = os.path.abspath(file_path)
    inspection = inspections.get(key)
    if inspection is None:
        inspection = inspect_file(key)
        inspections[key] = inspection
    return inspection


def _admission_error_code(inspection: FileInspection) -> str:
    return admission_error_type(inspection)


def _admission_warning_payloads(*inspections: FileInspection) -> list[dict[str, Any]]:
    payloads: list[dict[str, Any]] = []
    for inspection in inspections:
        if not inspection.warning_code:
            continue
        payloads.append(
            {
                "level": "warning",
                "code": inspection.warning_code,
                "message": render_file_inspection_warning(inspection),
                "file": inspection.file_path,
                "details": {
                    "relation": inspection.relation.value,
                    "decision": inspection.decision.value,
                    "declared_format": inspection.declared_format,
                    "detected_format": inspection.detected_format,
                },
            }
        )
    return payloads


def _add_json_warnings(presenter: Any, inspections: list[FileInspection]) -> None:
    for warning in _admission_warning_payloads(*inspections):
        presenter.add_warning(warning)


def _execute_single(
    controller: Any,
    action: str,
    file_path: str,
    target_format: str,
    options: dict[str, Any],
    args: argparse.Namespace,
    *,
    json_mode: bool = False,
    include_timing: bool = False,
    progress_cb: Any = None,
    deadline: Deadline | None = None,
    inspection: FileInspection | None = None,
    route: RuntimeRoute,
    configured_ocr_language: str | None = None,
) -> int:
    """Execute a single-file conversion through ApplicationController."""
    import uuid

    inspection = inspection or inspect_file(file_path)
    request_action, request_target = route.action_name, route.target
    input_ref = execution_request.file_ref_for_runtime(
        file_path,
        inspection,
        explicit_acceptance=bool(getattr(args, "use_detected_format", False)),
    )
    request_options = execution_request.project_request_options(
        args,
        options,
        route,
        configured_ocr_language=configured_ocr_language,
        source_format=input_ref.format,
    )

    request = ConversionRequest(
        request_id=str(uuid.uuid4()),
        input_refs=[input_ref],
        target_format=request_target,
        action_name=request_action,
        options=request_options,
        output_policy=execution_request.output_policy(args),
    )

    deadline = deadline or NoopDeadline()
    reservation = deadline.register(request)
    try:
        result = controller.execute_single(request)
    except FileNotFoundError as exc:
        if json_mode:
            from docwen_cli.presenters.json_presenter import JsonPresenter

            presenter = JsonPresenter(include_timing=include_timing)
            _add_json_warnings(presenter, [inspection])
            presenter.present_error(
                execution_request.public_command(args),
                str(exc),
                error_code="invalid_input",
            )
        else:
            print(f"{cli_t('cli.messages.error_prefix')}: {exc}", file=sys.stderr)
        return int(ExitCode.INVALID_INPUT)
    except DocWenError as exc:
        error_code = getattr(exc, "error_type", "conversion_failed")
        details = getattr(exc, "details", None)
        if json_mode:
            from docwen_cli.presenters.json_presenter import JsonPresenter

            presenter = JsonPresenter(include_timing=include_timing)
            _add_json_warnings(presenter, [inspection])
            presenter.present_error(
                execution_request.public_command(args),
                str(exc),
                error_code=str(error_code),
                details=details,
            )
        else:
            msg = str(exc)
            if request_action:
                msg += "\n" + cli_t(
                    "cli.messages.action_hint",
                    inspect="docwen inspect <file>",
                    list="docwen resources list optimizations",
                )
            print(f"{cli_t('cli.messages.error_prefix')}: {msg}", file=sys.stderr)
        return int(exit_code_from_error_code(str(error_code)))
    except Exception as exc:
        error_code = str(getattr(exc, "code", "conversion_failed"))
        if json_mode:
            from docwen_cli.presenters.json_presenter import JsonPresenter

            presenter = JsonPresenter(include_timing=include_timing)
            _add_json_warnings(presenter, [inspection])
            presenter.present_error(execution_request.public_command(args), str(exc), error_code=error_code)
        else:
            print(f"{cli_t('cli.messages.error_prefix')}: {exc}", file=sys.stderr)
        return int(exit_code_from_error_code(error_code))
    finally:
        deadline.release(request, reservation)

    deadline.finish()
    result = timeout_result(result, timed_out=deadline.timed_out)

    if json_mode:
        from docwen_cli.presenters.json_presenter import JsonPresenter

        presenter = JsonPresenter(include_timing=include_timing)
        _add_json_warnings(presenter, [inspection])
        presenter.present_single(
            result,
            command=execution_request.public_command(args),
            action_name=request_action,
            input_files=[file_path],
        )
    else:
        from docwen_cli.presenters.text_presenter import TextPresenter

        presenter = TextPresenter(
            quiet=getattr(args, "quiet", False),
            verbose=getattr(args, "verbose", False),
        )
        presenter.present_single(result)

    if progress_cb:
        progress_cb(cli_t("info_area.task_state_success"))

    return (
        int(ExitCode.OK)
        if getattr(result, "success", False)
        else int(exit_code_from_error_code(getattr(getattr(result, "error", None), "error_type", "unknown_error")))
    )


def _execute_batch(
    controller: Any,
    files: list[str],
    options: dict[str, Any],
    args: argparse.Namespace,
    *,
    continue_on_error: bool = False,
    max_workers: int = 1,
    progress_cb: Any = None,
    preflight: dict[str, ConversionResult],
    deadline: Deadline | None = None,
    inspections: dict[str, FileInspection] | None = None,
    routes_by_file: dict[str, RuntimeRoute],
    configured_ocr_language: str | None = None,
) -> int:
    """Execute a batch conversion using ``ThreadPoolExecutor`` with *max_workers*.

    Each file is converted in its own single-file request via
    ``controller.execute_single()``, respecting the ``--jobs`` parameter.
    """
    import uuid

    deadline = deadline or NoopDeadline()
    inspections = inspections if inspections is not None else {}

    # Bound concurrency to protect Office providers and memory-heavy converters.
    max_workers = min(max_workers, min(4, (os.cpu_count() or 2)))
    if max_workers < 1:
        max_workers = 1

    results: list[Any] = [preflight.get(path) for path in files]
    files_to_convert = [(i, path) for i, path in enumerate(files) if path not in preflight]
    seen_result_count = 0

    def _build_request(file_path: str) -> ConversionRequest:
        inspection = _inspection_for(file_path, inspections)
        route = routes_by_file[file_path]
        request_action, request_target = route.action_name, route.target
        input_ref = execution_request.file_ref_for_runtime(
            file_path,
            inspection,
            explicit_acceptance=bool(getattr(args, "use_detected_format", False)),
        )
        request_options = execution_request.project_request_options(
            args,
            options,
            route,
            configured_ocr_language=configured_ocr_language,
            source_format=input_ref.format,
        )
        return ConversionRequest(
            request_id=str(uuid.uuid4()),
            input_refs=[input_ref],
            target_format=request_target,
            action_name=request_action,
            options=request_options,
            output_policy=execution_request.output_policy(args),
        )

    requests_to_convert = []
    stopped = False
    for index, path in files_to_convert:
        if stopped:
            results[index] = stopped_result(f"batch-options-{index}", reason="previous_failure")
            continue
        try:
            request = _build_request(path)
        except ValueError as exc:
            if not getattr(args, "batch", False):
                raise
            results[index] = ConversionResult(
                task_id=f"batch-options-{index}",
                success=False,
                error=ConversionErrorInfo(error_type="invalid_input", message=str(exc)),
            )
            stopped = not continue_on_error
        else:
            requests_to_convert.append((index, request))

    def _on_result(index: int, result: Any) -> None:
        nonlocal seen_result_count
        results[index] = result
        seen_result_count += 1
        if progress_cb:
            progress_cb(f"... {seen_result_count}/{len(requests_to_convert)}")

    def _on_submit(count: int) -> None:
        if progress_cb:
            progress_cb(f"... {count}/{len(requests_to_convert)}")

    batch = execute_batch_requests(
        controller,
        requests_to_convert,
        batch_inputs=tuple(files),
        deadline=deadline,
        max_workers=max_workers,
        stop_on_error=not continue_on_error,
        on_result=_on_result,
        on_submit=_on_submit,
    )
    for index, result in batch.results.items():
        results[index] = result

    exit_code = _present_batch(
        args, files, results, inspections, interrupted=batch.interrupted, timed_out=batch.timed_out
    )
    if progress_cb:
        progress_cb(cli_t("info_area.task_state_success"))

    return exit_code


def _present_batch(
    args: argparse.Namespace,
    presentation_files: list[str],
    results: list[Any],
    inspections: dict[str, FileInspection],
    *,
    interrupted: bool = False,
    timed_out: bool = False,
) -> int:
    if getattr(args, "json", False):
        from docwen_cli.presenters.json_presenter import JsonPresenter

        presenter = JsonPresenter(include_timing=getattr(args, "timing", False))
        _add_json_warnings(presenter, list(inspections.values()))
        presenter.present_batch(
            results,
            command=execution_request.public_command(args),
            interrupted=interrupted,
            timed_out=timed_out,
            input_files=presentation_files,
            inspections=inspections,
        )
    else:
        from docwen_cli.presenters.text_presenter import TextPresenter

        presenter = TextPresenter(
            quiet=getattr(args, "quiet", False),
            verbose=getattr(args, "verbose", False),
        )
        presenter.present_batch(results, input_files=presentation_files)

    if interrupted:
        return int(ExitCode.CANCELLED)
    if timed_out:
        return int(ExitCode.TIMEOUT)
    return _batch_exit_code(results)


def _batch_exit_code(results: list[Any]) -> int:
    """Return the stable aggregate exit code for a completed batch."""
    success_count = sum(1 for result in results if getattr(result, "success", False))
    failed_count = len(results) - success_count
    if failed_count == 0:
        return int(ExitCode.OK)
    if success_count:
        return int(exit_code_from_error_code("batch_partial_failure"))

    first_error_type = "unknown_error"
    for result in results:
        if getattr(result, "success", False):
            continue
        first_error_type = str(getattr(getattr(result, "error", None), "error_type", "unknown_error"))
        break
    return int(exit_code_from_error_code(first_error_type))


def _invalid_file_result(index: int, reason: str, inspection: FileInspection | None) -> ConversionResult:
    code = _admission_error_code(inspection) if inspection else "invalid_input"
    diagnostic = (
        inspection.reason_code
        if inspection
        else ("unsupported_extension" if "扩展名" in reason or "extension" in reason else "invalid_input")
    )
    return ConversionResult(
        task_id=f"batch-invalid-{index}",
        success=False,
        error=ConversionErrorInfo(error_type=code, message=reason, diagnostic_code=diagnostic),
    )


def _execute_aggregate(
    controller: Any,
    action: str,
    files: list[str],
    target_format: str,
    options: dict[str, Any],
    args: argparse.Namespace,
    *,
    json_mode: bool = False,
    include_timing: bool = False,
    progress_cb: Any = None,
    deadline: Deadline | None = None,
    inspections: dict[str, FileInspection] | None = None,
    routes_by_file: dict[str, RuntimeRoute],
    configured_ocr_language: str | None = None,
) -> int:
    """Execute an aggregate (merge) operation — many files → one output.

    All input files are passed together in a single ``ConversionRequest``
    with multiple ``input_refs``.  The application layer's
    ``AggregateWorkflow`` passes them to the runtime as a group so the
    merge-capable converter produces a single merged output.
    """
    import uuid

    inspections = inspections if inspections is not None else {}

    if len(files) < 2:
        return _print_invalid_input(
            action,
            args,
            cli_t("cli.messages.error_aggregate_need_two", count=len(files)),
        )

    route = routes_by_file[files[0]]
    if any(routes_by_file[file_path].id != route.id for file_path in files[1:]):
        return _print_invalid_input(
            action,
            args,
            "Aggregate inputs do not resolve to one canonical runtime route."
            if getattr(args, "json", False)
            else cli_t("cli.messages.merge_route"),
        )
    request_action, request_target = route.action_name, route.target

    input_refs: list[FileRef] = []
    for fp in files:
        inspection = _inspection_for(fp, inspections)
        input_refs.append(
            execution_request.file_ref_for_runtime(
                fp,
                inspection,
                explicit_acceptance=bool(getattr(args, "use_detected_format", False)),
            )
        )
    request_options = execution_request.project_request_options(
        args,
        options,
        route,
        configured_ocr_language=configured_ocr_language,
        source_format=input_refs[0].format if input_refs else "",
    )

    request = ConversionRequest(
        request_id=str(uuid.uuid4()),
        input_refs=input_refs,
        target_format=request_target,
        action_name=request_action,
        options=request_options,
        output_policy=execution_request.output_policy(args),
    )

    if getattr(args, "dry_run", False):
        effective = execution_request.redacted_options(request_options)
        if json_mode:
            from docwen_cli.presenters.json_presenter import JsonPresenter

            presenter = JsonPresenter()
            _add_json_warnings(presenter, [_inspection_for(path, inspections) for path in files])
            presenter.present_data(
                command=execution_request.public_command(args),
                data={
                    "inputs": files,
                    "routing": {"target_format": request_target, "action_name": request_action},
                    "expected_output": request_target,
                    "effective_options": effective,
                },
                success=True,
            )
        elif not getattr(args, "quiet", False):
            print(f"{execution_request.public_command(args)} ({len(files)}) → {request_target}")
            for path in files:
                print(path)
            if effective:
                print(effective)
        return int(ExitCode.OK)

    deadline = deadline or NoopDeadline()
    reservation = deadline.register(request)
    try:
        result = controller.execute_aggregate(request, action)
    except DocWenError as exc:
        error_code = getattr(exc, "error_type", "conversion_failed")
        details = getattr(exc, "details", None)
        if json_mode:
            from docwen_cli.presenters.json_presenter import JsonPresenter

            presenter = JsonPresenter(include_timing=include_timing)
            _add_json_warnings(presenter, [_inspection_for(path, inspections) for path in files])
            presenter.present_error(
                execution_request.public_command(args),
                str(exc),
                error_code=str(error_code),
                details=details,
            )
        else:
            msg = str(exc)
            if action:
                msg += "\n" + cli_t(
                    "cli.messages.action_hint",
                    inspect="docwen inspect <file>",
                    list="docwen resources list optimizations",
                )
            print(f"{cli_t('cli.messages.error_prefix')}: {msg}", file=sys.stderr)
        return int(exit_code_from_error_code(str(error_code)))
    except Exception as exc:
        error_code = str(getattr(exc, "code", "conversion_failed"))
        if json_mode:
            from docwen_cli.presenters.json_presenter import JsonPresenter

            presenter = JsonPresenter(include_timing=include_timing)
            _add_json_warnings(presenter, [_inspection_for(path, inspections) for path in files])
            presenter.present_error(execution_request.public_command(args), str(exc), error_code=error_code)
        else:
            print(f"{cli_t('cli.messages.error_prefix')}: {exc}", file=sys.stderr)
        return int(exit_code_from_error_code(error_code))
    finally:
        deadline.release(request, reservation)

    deadline.finish()
    result = timeout_result(result, timed_out=deadline.timed_out)

    if json_mode:
        from docwen_cli.presenters.json_presenter import JsonPresenter

        presenter = JsonPresenter(include_timing=include_timing)
        _add_json_warnings(presenter, [_inspection_for(path, inspections) for path in files])
        presenter.present_single(
            result,
            command=execution_request.public_command(args),
            action_name=action,
            input_files=files,
        )
    else:
        from docwen_cli.presenters.text_presenter import TextPresenter

        presenter = TextPresenter(
            quiet=getattr(args, "quiet", False),
            verbose=getattr(args, "verbose", False),
        )
        presenter.present_single(result)

    if progress_cb:
        progress_cb(cli_t("info_area.task_state_success"))

    return (
        int(ExitCode.OK)
        if getattr(result, "success", False)
        else int(exit_code_from_error_code(getattr(getattr(result, "error", None), "error_type", "unknown_error")))
    )


def _execute_dry_run(
    action: str,
    file_path: str,
    target_format: str,
    options: dict[str, Any],
    args: argparse.Namespace,
    *,
    inspection: FileInspection | None = None,
    route: RuntimeRoute,
    configured_ocr_language: str | None = None,
) -> int:
    """Execute a dry-run: detect format, resolve route, print info."""
    json_mode = bool(getattr(args, "json", False))
    inspection = inspection or inspect_file(file_path)
    request_action, request_target = route.action_name, route.target
    route_ref = execution_request.file_ref_for_runtime(
        file_path,
        inspection,
        explicit_acceptance=bool(getattr(args, "use_detected_format", False)),
    )
    source_format = str(route_ref.format or "unknown").strip().lower()
    source_category = str(route_ref.category or "other").strip().lower()
    source_candidates = list(
        dict.fromkeys(
            candidate
            for candidate in (source_format, source_category)
            if candidate and candidate not in {"unknown", "other"}
        )
    )
    category_fallback = source_category if source_category not in {"", "other", source_format} else None
    effective_options = execution_request.project_request_options(
        args,
        options,
        route,
        configured_ocr_language=configured_ocr_language,
        source_format=source_format,
    )

    if json_mode:
        from docwen_cli.presenters.json_presenter import JsonPresenter

        presenter = JsonPresenter()
        _add_json_warnings(presenter, [inspection])
        presenter.present_data(
            command=execution_request.public_command(args),
            data={
                "detected_format": inspection.detected_format,
                "detected_category": inspection.detected_category,
                "workflow_category": inspection.workflow_category,
                "routing": {
                    "status": "deferred_to_runtime",
                    "source_format": source_format,
                    "source_category": source_category,
                    "source_candidates": source_candidates,
                    "category_fallback": category_fallback,
                    "target_format": request_target,
                    "action_name": request_action,
                },
                "expected_output": f"{request_target}",
                "effective_options": execution_request.redacted_options(effective_options),
                "admission": inspection.to_dict(),
            },
            success=True,
        )
    elif not getattr(args, "quiet", False):
        print(f"{cli_t('cli.messages.format')}: {inspection.detected_format}")
        print(f"{cli_t('cli.messages.category')}: {inspection.detected_category}")
        print(f"{cli_t('cli.messages.workflow')}: {inspection.workflow_category}")
        print(f"{cli_t('cli.messages.admission')}: {inspection.decision.value}")
        if inspection.warning_message:
            print(f"{cli_t('cli.result.warning')}: {render_file_inspection_warning(inspection)}", file=sys.stderr)
        print(f"{cli_t('cli.messages.candidates')}: {' -> '.join(source_candidates) or '—'}")
        if category_fallback:
            print(f"{cli_t('cli.messages.fallback')}: {category_fallback}")
        print(cli_t("cli.messages.routing"))
        print(f"{cli_t('cli.messages.target')}: {request_target}")
        effective = execution_request.redacted_options(effective_options)
        if effective:
            print(f"{cli_t('cli.messages.options')}:", effective)

    return int(ExitCode.OK)


# ── Registrar for argparser ────────────────────────────────────────
