from __future__ import annotations

import hashlib
import importlib.util
import json
import shutil
import sys
from pathlib import Path

import pytest
from jsonschema.exceptions import ValidationError

pytestmark = pytest.mark.contract

EXPECTED_SEMANTIC_CODES = {
    "markdown_resource_requests": {"token_digest_mismatch", "definition_range_invalid"},
    "markdown_resource_bindings": {"analysis_digest_mismatch", "binding_kind_invalid"},
    "bundle": {
        "dangling_entry",
        "dangling_relation",
        "duplicate_artifact_id",
        "duplicate_artifact_locator",
        "duplicate_entry",
        "duplicate_entry_ordinal",
        "duplicate_relation_ordinal",
        "duplicate_page_index",
        "incompatible_entry_role",
        "incompatible_relation",
        "invalid_suggested_name",
        "incomplete_page_sequence",
        "invalid_page_range",
        "missing_relation_ordinal",
        "missing_page_fragment_semantics",
        "multiple_structural_owners",
        "orphan_artifact",
        "owned_entry",
        "page_count_mismatch",
        "page_ordinal_mismatch",
        "page_source_mismatch",
        "preferred_entry_count",
        "relation_cycle",
        "self_relation",
        "resource_page_mismatch",
        "unexpected_page_semantics",
    },
    "framing": {
        "frame_length_mismatch",
        "frame_too_large",
        "invalid_frame_header",
        "invalid_frame_payload",
    },
    "trace": {
        "bundle_task_mismatch",
        "dangling_diagnostic_artifact",
        "duplicate_input_logical_path",
        "duplicate_request_id",
        "duplicate_task_id",
        "duplicate_plan_id",
        "plan_capability_mismatch",
        "unknown_execute_plan",
        "input_slot_cardinality_mismatch",
        "input_slot_kind_mismatch",
        "input_slot_media_type_mismatch",
        "missing_terminal",
        "nonmonotonic_sequence",
        "notification_after_terminal",
        "notification_before_acceptance",
        "unknown_cancel_task",
        "unmatched_request",
        "unmatched_response",
        "undeclared_input_role",
    },
}


def _load_validator_module():
    project_root = Path(__file__).resolve().parents[2]
    script_path = project_root / "tools" / "validate_contracts.py"
    spec = importlib.util.spec_from_file_location("docwen_validate_contracts", script_path)
    assert spec is not None
    assert spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def test_machine_protocol_v2_contract_set_is_conformant() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"

    summary = validator.validate_contract_set(contracts_root)

    assert summary.schemas == 11
    assert summary.valid_fixtures == 28
    assert summary.invalid_fixtures == 84
    manifest = validator_json(contracts_root / "conformance-manifest.json")
    assert {(record["name"], record["id"], record["path"]) for record in manifest["schemas"]} == {
        (
            "artifact_bundle",
            "urn:docwen:schema:artifact-bundle:v3",
            "schemas/docwen.artifact_bundle.v3.schema.json",
        ),
        (
            "machine",
            "urn:docwen:schema:machine-protocol:v2",
            "schemas/docwen.machine.v2.schema.json",
        ),
        (
            "machine_diagnostic_evidence",
            "urn:docwen:schema:machine-diagnostic-evidence:v1",
            "schemas/docwen.machine.diagnostic_evidence.v1.schema.json",
        ),
        (
            "markdown_resource_requests",
            "urn:docwen:schema:markdown-resource-requests:v1",
            "schemas/docwen.markdown_resource_requests.v1.schema.json",
        ),
        (
            "markdown_resource_bindings",
            "urn:docwen:schema:markdown-resource-bindings:v1",
            "schemas/docwen.markdown_resource_bindings.v1.schema.json",
        ),
        (
            "numbering_export_plan",
            "urn:docwen:schema:numbering-export-plan:v1",
            "schemas/docwen.numbering_export_plan.v1.schema.json",
        ),
        (
            "proofread_report",
            "urn:docwen:schema:proofread-report:v2",
            "schemas/docwen.proofread_report.v2.schema.json",
        ),
        (
            "candidate_evidence_index",
            "urn:docwen:schema:candidate-evidence-index:v4",
            "schemas/docwen.candidate_evidence_index.v4.schema.json",
        ),
        (
            "candidate_receipt",
            "urn:docwen:schema:candidate-receipt:v4",
            "schemas/docwen.candidate_receipt.v4.schema.json",
        ),
        (
            "resolved_document",
            "urn:docwen:schema:resolved-document:v1",
            "schemas/docwen.resolved_document.v1.schema.json",
        ),
        (
            "semantic_bibliography",
            "urn:docwen:schema:semantic-bibliography:v1",
            "schemas/docwen.semantic_bibliography.v1.schema.json",
        ),
    }


def test_markdown_vectors_bind_exact_file_bytes_and_only_known_analyses(tmp_path: Path) -> None:
    validator = _load_validator_module()
    root = tmp_path / "contracts"
    for directory in ("schemas", "fixtures"):
        shutil.copytree(validator.DEFAULT_CONTRACTS_ROOT / directory, root / directory)
    manifest = validator_json(validator.DEFAULT_CONTRACTS_ROOT / "conformance-manifest.json")
    manifest["fixtures"].reverse()
    inventory = root / "conformance-manifest.json"
    inventory.write_text(json.dumps(manifest), encoding="utf-8")
    validator.validate_contract_set(root)
    analysis = root / "fixtures/valid/markdown-resource-requests.json"
    original = analysis.read_bytes()
    analysis.write_bytes(original + b"\n")
    with pytest.raises(AssertionError, match="non-canonical"):
        validator.validate_contract_set(root)
    analysis.write_bytes(original)
    binding = next(row for row in manifest["fixtures"] if row.get("analysis"))
    binding["analysis"] = "fixtures/invalid/markdown-resource-requests.token-digest.json"
    inventory.write_text(json.dumps(manifest), encoding="utf-8")
    with pytest.raises(ValueError, match="missing valid analysis"):
        validator.validate_contract_set(root)


def test_resolved_numbering_capability_is_exact_two_and_rejects_legacy_shape() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    trace = validator_json(contracts_root / "fixtures" / "valid" / "machine.resolved-numbering.trace.json")
    capability = trace[1]["result"]["capabilities"][0]

    assert capability["input_shape"]["slots"] == [
        {
            "role": "neutral_document",
            "kind": "document",
            "media_types": ["application/vnd.docwen.resolved-document+json"],
            "min_items": 1,
            "max_items": 1,
        },
        {
            "role": "numbering_export_plan",
            "kind": "resource",
            "media_types": ["application/vnd.docwen.numbering-export-plan+json"],
            "min_items": 1,
            "max_items": 1,
        },
    ]
    assert [item["role"] for item in trace[2]["params"]["inputs"]] == [
        "neutral_document",
        "numbering_export_plan",
    ]
    assert {
        "remove_numbering",
        "add_numbering",
        "numbering_scheme",
        "heading_numbering_render_mode",
    }.isdisjoint(capability["options_schema"]["properties"])

    source_shape = json.loads(json.dumps(trace))
    source_shape[1]["result"]["capabilities"][0]["input_shape"]["slots"][0]["role"] = "source"
    with pytest.raises(validator.SemanticContractError) as rejected_shape:
        validator.validate_trace(source_shape, requires_terminal=False)
    assert rejected_shape.value.code == "invalid_resolved_numbering_slots"

    legacy_options = json.loads(json.dumps(trace))
    legacy_options[1]["result"]["capabilities"][0]["options_schema"]["properties"]["add_numbering"] = {
        "type": "boolean",
        "default": False,
    }
    with pytest.raises(validator.SemanticContractError) as rejected_options:
        validator.validate_trace(legacy_options, requires_terminal=False)
    assert rejected_options.value.code == "legacy_numbering_option_exposed"


def test_semantic_fixture_inventory_covers_each_normative_error_once() -> None:
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    manifest = validator_json(contracts_root / "conformance-manifest.json")

    for document_type, expected_codes in EXPECTED_SEMANTIC_CODES.items():
        actual_codes = [
            record["error_code"]
            for record in manifest["fixtures"]
            if record["document_type"] == document_type and record["expect"] == "invalid_semantic"
        ]
        assert len(actual_codes) == len(set(actual_codes))
        assert set(actual_codes) == expected_codes


def test_framing_oracle_mismatch_is_a_harness_error_not_a_negative_fixture() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    payload = validator_json(contracts_root / "fixtures" / "valid" / "machine.framing.json")
    payload["expected_messages"] = []

    with pytest.raises(validator.SemanticContractError) as rejected:
        validator.validate_framing_fixture(payload)

    assert rejected.value.code == "framing_oracle_mismatch"
    manifest = validator_json(contracts_root / "conformance-manifest.json")
    assert all(record.get("error_code") != "framing_oracle_mismatch" for record in manifest["fixtures"])


def test_route_semantics_are_consumer_neutral() -> None:
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    gongwen = validator_json(contracts_root / "fixtures" / "valid" / "artifact-bundle.gongwen.json")
    ocr = validator_json(contracts_root / "fixtures" / "valid" / "artifact-bundle.ocr.json")
    worksheets = validator_json(contracts_root / "fixtures" / "valid" / "artifact-bundle.worksheets.json")

    assert {relation["type"] for relation in gongwen["relations"]} == {"attachment_of", "resource_of"}
    assert {artifact["kind"] for artifact in ocr["artifacts"]} == {"document", "fragment", "resource"}
    assert {relation["role"] for relation in ocr["relations"] if relation["type"] == "fragment_of"} == {"ocr_page"}
    page_relations = [relation for relation in ocr["relations"] if relation["role"] == "ocr_page"]
    assert [relation["page_fragment"]["page_index"] for relation in page_relations] == [1, 2, 3, 4]
    assert [relation["page_fragment"]["ocr_status"] for relation in page_relations] == [
        "success",
        "no_text",
        "recognition_failed",
        "success",
    ]
    assert len([artifact for artifact in ocr["artifacts"] if artifact["kind"] == "fragment"]) == 4
    assert len([artifact for artifact in ocr["artifacts"] if artifact["kind"] == "resource"]) == 5
    assert [entry["role"] for entry in worksheets["entries"]] == ["worksheet", "worksheet"]

    serialized = str([gongwen, ocr, worksheets]).lower()
    for forbidden in ("wenleaf", "workspace", "folder node", "folder_note", "obsidian", "page tree", "pkwf"):
        assert forbidden not in serialized


def test_offline_validator_accepts_document_node_manifest_relation() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    payload = validator_json(contracts_root / "fixtures" / "valid" / "artifact-bundle.gongwen.json")
    payload["artifacts"].append(
        {
            "artifact_id": "resource.document-node-manifest",
            "kind": "resource",
            "locator": "documents/docwen-node.json",
            "logical_path": "notice/docwen-node.json",
            "suggested_name": "docwen-node.json",
            "media_type": "application/vnd.docwen.document-node+json",
            "size_bytes": 3,
            "sha256": "4444444444444444444444444444444444444444444444444444444444444444",
        }
    )
    payload["relations"].append(
        {
            "type": "resource_of",
            "source_artifact_id": "resource.document-node-manifest",
            "target_artifact_id": "document.main",
            "role": "manifest",
            "ordinal": 0,
        }
    )

    validator.validate_bundle(payload)


def test_physical_page_capability_declares_closed_relation_payloads() -> None:
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    payload = validator_json(contracts_root / "fixtures" / "valid" / "machine.capability-list.response.json")
    capability = payload["result"]["capabilities"][0]

    assert capability["capability_id"] == "convert.pdf.to_markdown"
    assert capability["output_shape"]["relation_payloads"] == ["page_fragment", "page_resource"]
    assert capability["options_schema"]["required"] == []
    assert capability["options_schema"]["additionalProperties"] is False
    assert capability["options_schema"]["properties"]["recognize_text"] == {
        "type": "boolean",
        "default": False,
    }
    assert capability["options_schema"]["properties"]["preserve_resources"] == {
        "type": "boolean",
        "default": True,
    }
    assert "to_md_enable_ocr" not in capability["options_schema"]["properties"]
    assert "to_md_keep_images" not in capability["options_schema"]["properties"]
    assert [item["code"] for item in capability["limitations"]] == [
        "physical_page_ocr.best_effort",
        "physical_page_ocr.consumer_owned_import",
        "runtime_route_limitation",
    ]
    serialized = json.dumps(capability, ensure_ascii=False).casefold()
    for forbidden in ("page_nodes", "pkwf", "wenleaf"):
        assert forbidden not in serialized


def test_physical_page_lifecycle_trace_uses_only_v4_public_fidelity_options() -> None:
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    trace = validator_json(contracts_root / "fixtures" / "valid" / "machine.task-lifecycle.trace.json")
    plan_request = next(message for message in trace if message.get("method") == "task/plan")
    plan_response = next(message for message in trace if message.get("id") == 3 and "result" in message)

    assert plan_request["params"]["options"]["recognize_text"] is True
    assert plan_request["params"]["options"]["preserve_resources"] is False
    assert plan_response["result"]["effective_options"]["recognize_text"] is True
    assert plan_response["result"]["effective_options"]["preserve_resources"] is False
    serialized = json.dumps([plan_request, plan_response], ensure_ascii=False)
    assert "to_md_enable_ocr" not in serialized
    assert "to_md_keep_images" not in serialized


def test_machine_schema_rejects_unknown_relation_payload_name() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    payload = validator_json(contracts_root / "fixtures" / "valid" / "machine.capability-list.response.json")
    payload["result"]["capabilities"][0]["output_shape"]["relation_payloads"].append("node_tree")

    manifest = validator_json(contracts_root / "conformance-manifest.json")
    validators, _ = validator._build_validators(contracts_root, manifest)
    with pytest.raises(ValidationError):
        validators["machine"].validate(payload)


def test_offline_validator_rejects_page_fragments_owned_by_nonentry_document() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    payload = validator_json(contracts_root / "fixtures" / "valid" / "artifact-bundle.ocr.json")
    primary_id = payload["entries"][0]["artifact_id"]
    secondary_id = "document.secondary"
    payload["artifacts"].append(
        {
            "artifact_id": secondary_id,
            "kind": "document",
            "locator": "secondary.md",
            "suggested_name": "secondary.md",
            "media_type": "text/markdown",
            "size_bytes": 0,
            "sha256": "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855",
        }
    )
    payload["relations"].append(
        {
            "type": "attachment_of",
            "source_artifact_id": secondary_id,
            "target_artifact_id": primary_id,
            "role": "attachment",
            "ordinal": 0,
        }
    )
    for relation in payload["relations"]:
        if relation["type"] == "fragment_of" and relation["role"] == "ocr_page":
            relation["target_artifact_id"] = secondary_id

    with pytest.raises(validator.SemanticContractError) as rejected:
        validator.validate_bundle(payload)

    assert rejected.value.code == "unexpected_page_semantics"


def test_offline_validator_rejects_page_resource_owned_by_nonentry_document() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    payload = validator_json(contracts_root / "fixtures" / "valid" / "artifact-bundle.ocr.json")
    primary_id = payload["entries"][0]["artifact_id"]
    secondary_id = "document.secondary"
    payload["artifacts"].append(
        {
            "artifact_id": secondary_id,
            "kind": "document",
            "locator": "secondary.md",
            "suggested_name": "secondary.md",
            "media_type": "text/markdown",
            "size_bytes": 0,
            "sha256": "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855",
        }
    )
    payload["relations"].append(
        {
            "type": "attachment_of",
            "source_artifact_id": secondary_id,
            "target_artifact_id": primary_id,
            "role": "attachment",
            "ordinal": 0,
        }
    )
    unresolved = next(
        relation
        for relation in payload["relations"]
        if relation["type"] == "resource_of" and "page_resource" not in relation
    )
    unresolved["target_artifact_id"] = secondary_id
    unresolved["page_resource"] = {"source_page": 1}

    with pytest.raises(validator.SemanticContractError) as rejected:
        validator.validate_bundle(payload)

    assert rejected.value.code == "resource_page_mismatch"


@pytest.mark.parametrize("only", [None, "analyze.markdown_source.resources", "convert.markdown_bound.to_docx"])
def test_trace_limits_markdown_discovery_to_negotiated_2_1(only: str | None) -> None:
    validator = _load_validator_module()
    valid = validator.DEFAULT_CONTRACTS_ROOT / "fixtures" / "valid"
    init = validator_json(valid / "machine.initialize.request.json")
    reply = validator_json(valid / "machine.initialize.response.json")
    listing = {"jsonrpc": "2.0", "id": 2, "method": "capability/list", "params": {}}
    catalog = validator_json(valid / "machine.markdown-bound.response.json")
    if only:
        entries = catalog["result"]["capabilities"]
        catalog["result"]["capabilities"] = [item for item in entries if item["capability_id"] == only]

    legacy = validator_json(valid / "machine.capability-list.response.json")
    validator.validate_trace([init, reply, listing, legacy], requires_terminal=False)
    with pytest.raises(validator.SemanticContractError, match="protocol_mismatch"):
        validator.validate_trace([init, reply, listing, catalog], requires_terminal=False)

    upgrade = validator_json(valid / "machine.initialize.v2-1.request.json")
    reply["result"]["protocol"]["minor"] = 1
    validator.validate_trace([upgrade, reply, listing, catalog], requires_terminal=False)


def test_trace_rejects_successful_renegotiation_only() -> None:
    validator = _load_validator_module()
    valid = validator.DEFAULT_CONTRACTS_ROOT / "fixtures" / "valid"
    init = validator_json(valid / "machine.initialize.request.json")
    reply = validator_json(valid / "machine.initialize.response.json")
    upgrade = validator_json(valid / "machine.initialize.v2-1.request.json")
    upgrade["id"] = 2
    accepted = validator_json(valid / "machine.initialize.response.json")
    accepted["id"] = 2
    accepted["result"]["protocol"]["minor"] = 1
    denied = {"jsonrpc": "2.0", "id": 2, "error": {"code": -32600, "message": "Already initialized"}}
    validator.validate_trace([init, reply, upgrade, denied], requires_terminal=False)
    with pytest.raises(validator.SemanticContractError, match="protocol_mismatch"):
        validator.validate_trace([init, reply, upgrade, accepted], requires_terminal=False)


@pytest.mark.parametrize("capability", ["analyze.markdown_source.resources", "convert.markdown_bound.to_docx"])
def test_trace_allows_2_0_to_reject_but_never_accept_direct_markdown_plan(capability: str) -> None:
    validator = _load_validator_module()
    valid = validator.DEFAULT_CONTRACTS_ROOT / "fixtures" / "valid"
    init = validator_json(valid / "machine.initialize.request.json")
    reply = validator_json(valid / "machine.initialize.response.json")
    plan, accepted = validator_json(valid / "machine.task-lifecycle.trace.json")[:2]
    plan["params"]["capability_id"] = capability
    accepted["result"]["capability_id"] = capability
    denied = {"jsonrpc": "2.0", "id": plan["id"], "error": {"code": -32602, "message": "Unknown capability"}}
    validator.validate_trace([init, reply, plan, denied], requires_terminal=False)
    with pytest.raises(validator.SemanticContractError, match="protocol_mismatch"):
        validator.validate_trace([init, reply, plan, accepted], requires_terminal=False)


def test_trace_2_1_analysis_completes_with_the_canonical_analysis_file() -> None:
    validator = _load_validator_module()
    valid = validator.DEFAULT_CONTRACTS_ROOT / "fixtures" / "valid"
    trace = validator_json(valid / "machine.markdown-analysis.trace.json")
    init, reply, plan, issued, execute, accepted, terminal = trace
    assert init == validator_json(valid / "machine.initialize.v2-1.request.json")
    assert reply["result"]["protocol"] == init["params"]["protocol"]
    assert plan["params"]["capability_id"] == "analyze.markdown_source.resources"
    assert issued["result"]["plan_id"] == execute["params"]["plan_id"]
    assert terminal["method"] == "task/completed"
    assert terminal["params"]["task_id"] == accepted["result"]["task_id"]
    [artifact] = terminal["params"]["bundle"]["artifacts"]
    payload = (valid / "markdown-resource-requests.json").read_bytes()
    assert artifact["size_bytes"] == len(payload)
    assert artifact["sha256"] == hashlib.sha256(payload).hexdigest()
    assert json.loads(payload)["source"]["sha256"] == plan["params"]["inputs"][0]["sha256"]


def test_trace_only_accepts_plans_already_issued_at_request_time() -> None:
    validator = _load_validator_module()
    valid = validator.DEFAULT_CONTRACTS_ROOT / "fixtures" / "valid"
    init, reply, plan, issued, execute, accepted, _ = validator_json(valid / "machine.markdown-analysis.trace.json")
    with pytest.raises(validator.SemanticContractError, match="protocol_mismatch"):
        validator.validate_trace([init, plan, reply, issued], requires_terminal=False)
    for messages in (
        [init, reply, execute, accepted],
        [plan, execute, issued, accepted],
        [init, reply, plan, execute, issued, accepted],
    ):
        with pytest.raises(validator.SemanticContractError, match="unknown_execute_plan"):
            validator.validate_trace(messages, requires_terminal=False)


def test_trace_rejected_execution_does_not_consume_a_plan_but_acceptance_does() -> None:
    validator = _load_validator_module()
    valid = validator.DEFAULT_CONTRACTS_ROOT / "fixtures" / "valid"
    init, reply, plan, issued, execute, accepted, terminal = validator_json(
        valid / "machine.markdown-analysis.trace.json"
    )
    retry = {**execute, "id": 5}
    denied = {"jsonrpc": "2.0", "id": 5, "error": {"code": -32602, "message": "Task admission failed"}}
    prefix = [init, reply, plan, issued]
    validator.validate_trace([*prefix, retry, denied, execute, accepted, terminal], requires_terminal=True)
    validator.validate_trace([*prefix, execute, accepted, terminal, retry, denied], requires_terminal=True)
    second = {**accepted, "id": 5, "result": {"task_id": "task.second", "state": "accepted"}}
    with pytest.raises(validator.SemanticContractError, match="unknown_execute_plan"):
        validator.validate_trace([*prefix, execute, accepted, terminal, retry, second], requires_terminal=False)


def test_typed_input_trace_rejects_in_stable_first_error_order() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"

    expected = [
        ("machine.duplicate-input-logical-path.trace.json", "duplicate_input_logical_path"),
        ("machine.undeclared-input-role.trace.json", "undeclared_input_role"),
        ("machine.input-slot-kind-mismatch.trace.json", "input_slot_kind_mismatch"),
        ("machine.input-slot-media-type-mismatch.trace.json", "input_slot_media_type_mismatch"),
        ("machine.input-slot-cardinality-mismatch.trace.json", "input_slot_cardinality_mismatch"),
    ]
    for filename, code in expected:
        trace = validator_json(contracts_root / "fixtures" / "invalid" / filename)
        with pytest.raises(validator.SemanticContractError) as rejected:
            validator.validate_trace(trace, requires_terminal=False)
        assert rejected.value.code == code


def test_failed_trace_rejects_artifact_bound_diagnostic_without_bundle() -> None:
    validator = _load_validator_module()
    contracts_root = Path(__file__).resolve().parents[2] / "contracts"
    trace = validator_json(contracts_root / "fixtures" / "valid" / "machine.task-failed.trace.json")
    terminal = next(message for message in trace if message.get("method") == "task/failed")
    terminal["params"]["diagnostics"] = [
        {
            "severity": "error",
            "code": "recognition_failed",
            "message": "page failed",
            "artifact_id": "artifact.unavailable",
        }
    ]

    with pytest.raises(validator.SemanticContractError) as rejected:
        validator.validate_trace(trace, requires_terminal=True)

    assert rejected.value.code == "dangling_diagnostic_artifact"


def validator_json(path: Path):
    return json.loads(path.read_text(encoding="utf-8"))
