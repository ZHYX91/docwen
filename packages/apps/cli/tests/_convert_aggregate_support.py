"""Aggregate conversion arguments, input inspections and controller fixtures."""

from __future__ import annotations

import argparse
import os
from pathlib import Path
from unittest.mock import MagicMock

from tests.support.cli import make_controller_mock_with_cancellation

from docwen_application.runtime_capability_catalog import RuntimeRoute
from docwen_core.models import (
    AdmissionDecision,
    DetectionConfidence,
    DetectionMethod,
    FileInspection,
    FormatRelation,
    StructureStatus,
)


def _fake_args(extra: dict | None = None) -> argparse.Namespace:
    """Build a minimal namespace for normalized aggregate commands."""
    ns = argparse.Namespace()
    # Common args
    ns.action = ""
    ns.json = False
    ns.quiet = False
    ns.verbose = False
    ns.timing = False
    ns.batch = False
    ns.jobs = 1
    ns.continue_on_error = False
    ns.output = None
    ns.dry_run = False
    ns.template = None
    ns.check = []
    ns.extract_img = False
    ns.no_extract_img = False
    ns.ocr = False
    ns.image_mode = None
    ns.ocr_placement = None
    ns.clean_numbering = None
    ns.add_numbering = None
    ns.heading_merge_mode = None
    # Files
    ns.files = ["/test/a.pdf", "/test/b.pdf"]
    # Aggregate-specific
    ns.pages = None
    ns.dpi = None
    ns.mode = None
    ns.keep_alpha = False

    if extra:
        for k, v in extra.items():
            setattr(ns, k, v)
    return ns


_FORMAT_BY_SUFFIX = {
    ".csv": ("csv", "spreadsheet"),
    ".jpg": ("jpeg", "image"),
    ".pdf": ("pdf", "layout"),
    ".png": ("png", "image"),
    ".xlsx": ("xlsx", "spreadsheet"),
}


def _inspection(path: str) -> FileInspection:
    """Build a frozen valid inspection for request-construction unit tests."""

    absolute = os.path.abspath(path)
    extension = Path(path).suffix.lower()
    detected_format, category = _FORMAT_BY_SUFFIX[extension]
    declared_format = "jpeg" if extension == ".jpg" else extension.lstrip(".")
    relation = FormatRelation.EQUIVALENT_ALIAS if extension == ".jpg" else FormatRelation.EXACT_MATCH
    return FileInspection(
        file_path=absolute,
        size_bytes=16,
        mtime_ns=0,
        extension=extension,
        declared_format=declared_format,
        declared_category=category,
        detected_format=detected_format,
        detected_category=category,
        workflow_category=category,
        detection_method=DetectionMethod.SIGNATURE,
        confidence=DetectionConfidence.CERTAIN,
        structure_status=StructureStatus.VALID,
        relation=relation,
        decision=AdmissionDecision.ALLOW,
        declared_supported=True,
        detected_supported=True,
    )


def _inspection_map(files: list[str]) -> dict[str, FileInspection]:
    return {os.path.abspath(path): _inspection(path) for path in files}


def _aggregate_routes(files: list[str], action: str, target: str) -> dict[str, RuntimeRoute]:
    resolved_target = "tif" if action == "merge_images_to_tiff" else target
    route_id = f"test:{action}:{resolved_target}"
    return {
        file_path: RuntimeRoute(
            id=route_id,
            operation="action",
            source=_inspection(file_path).workflow_category,
            source_category=_inspection(file_path).workflow_category,
            target=resolved_target,
            action_name=action,
            available=True,
            state="available",
            options=("merge_mode",) if action == "merge_tables" else (),
        )
        for file_path in files
    }


def _accept_files(files: list[str], **kwargs: object) -> tuple[list[str], list[object], list[object]]:
    """Stand in for validation while preserving its frozen-inspection output."""

    cache = kwargs.get("inspection_cache")
    assert isinstance(cache, dict)
    cache.update(_inspection_map(files))
    return files, [], []


def _aggregate_capability_projection() -> dict[str, object]:
    """Return the canonical category routes used by aggregate integration tests."""

    routes_by_source: list[tuple[str, str, dict[str, object]]] = [
        (
            "pdf",
            "layout",
            {
                "id": "print:pdf:pdf:merge_pdfs",
                "operation": "action",
                "source": "pdf",
                "target": "pdf",
                "action": "merge_pdfs",
                "available": True,
                "state": "available",
                "options": [],
            },
        ),
        (
            "spreadsheet",
            "spreadsheet",
            {
                "id": "spreadsheet:spreadsheet:xlsx:merge_tables",
                "operation": "action",
                "source": "spreadsheet",
                "target": "xlsx",
                "action": "merge_tables",
                "available": True,
                "state": "available",
                "options": ["merge_mode"],
            },
        ),
        (
            "image",
            "image",
            {
                "id": "image:image:tif:merge_images_to_tiff",
                "operation": "action",
                "source": "image",
                "target": "tif",
                "action": "merge_images_to_tiff",
                "available": True,
                "state": "available",
                "options": [],
            },
        ),
    ]
    sources = [
        {"id": source_id, "category": category, "available": True, "routes": [route]}
        for source_id, category, route in routes_by_source
    ]
    return {
        "resource": "formats",
        "contract": {"id": "docwen.runtime-capabilities", "version": 1},
        "runtime": {"state": "available", "platform": "windows"},
        "security": {"dependency_egress_guard": {}},
        "gates": [],
        "sources": sources,
        "counts": {
            "sources": 3,
            "routes": 3,
            "available_routes": 3,
            "unavailable_routes": 0,
            "actions": 3,
        },
    }


def _aggregate_controller() -> MagicMock:
    controller = make_controller_mock_with_cancellation()
    controller.has_runtime = True
    controller.describe_runtime_capabilities.return_value = _aggregate_capability_projection()
    controller.execute_aggregate.return_value = MagicMock(success=True)
    return controller
