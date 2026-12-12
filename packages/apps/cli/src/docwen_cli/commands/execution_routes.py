"""Canonical mapping between public execution commands and runtime actions."""

from __future__ import annotations

from dataclasses import dataclass

from docwen_application.controller import CapabilityUnavailableError
from docwen_application.conversion_routes import available_conversion_routes, resolve_conversion_route_plan
from docwen_application.runtime_capability_catalog import RuntimeCapabilityCatalog, RuntimeRoute
from docwen_core.models.file_inspection import FileInspection


@dataclass(frozen=True, slots=True)
class ExecutionRoute:
    public_path: str
    action: str


STATIC_EXECUTION_ROUTES: dict[str, ExecutionRoute] = {
    "validate": ExecutionRoute("validate", "validate"),
    "number markdown": ExecutionRoute("number markdown", "process_md_numbering"),
    "merge pdf": ExecutionRoute("merge pdf", "merge_pdfs"),
    "merge tables": ExecutionRoute("merge tables", "merge_tables"),
    "merge images": ExecutionRoute("merge images", "merge_images_to_tiff"),
    "split pdf": ExecutionRoute("split pdf", "split_pdf"),
    "batch validate": ExecutionRoute("batch validate", "validate"),
}


def route_for_public_command(
    public_path: str,
) -> ExecutionRoute:
    """Resolve one parser-owned public path to action intent only.

    Named-action targets belong to the canonical Runtime route catalog.  The
    parser never carries a second source/target capability table.
    """

    if public_path in {"convert", "batch convert"}:
        return ExecutionRoute(public_path, "")
    return STATIC_EXECUTION_ROUTES[public_path]


def resolve_runtime_route(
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


__all__ = [
    "STATIC_EXECUTION_ROUTES",
    "ExecutionRoute",
    "resolve_runtime_route",
    "route_for_public_command",
]
