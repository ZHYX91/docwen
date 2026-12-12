// Adapted from DocWen for OpenClaw, MIT, Copyright (c) 2026 ZhengYX.
import type { Bundle, JsonObject, Relation } from "./types.js";

// Enforce the same document limits before stage access and during parsing.
export const MARKDOWN_ANALYSIS_LIMIT_BYTES = 8 * 1024 * 1024;
export const PROOFREAD_REPORT_LIMIT_BYTES = 16 * 1024 * 1024;

export function isJsonObject(value: unknown): value is JsonObject {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

type Invalid = (message: string) => Error;

export function fields(
  value: unknown,
  required: string[],
  optional: string[],
  name: string,
  invalid: Invalid,
): JsonObject {
  if (
    !isJsonObject(value) ||
    required.some((key) => !Object.hasOwn(value, key)) ||
    Object.keys(value).some((key) => !required.includes(key) && !optional.includes(key))
  ) {
    throw invalid(`Artifact Bundle has invalid or unknown fields in ${name}.`);
  }
  return value;
}

function boundedText(
  value: unknown,
  maximum: number,
  name: string,
  invalid: Invalid,
  pattern?: RegExp,
): void {
  if (
    typeof value !== "string" ||
    value.length === 0 ||
    value.length > maximum * 2 || [...value].length > maximum ||
    (pattern && !pattern.test(value))
  ) {
    throw invalid(`Artifact Bundle has invalid ${name}.`);
  }
}

export const IDENTIFIER = /^[A-Za-z0-9][A-Za-z0-9._:-]*$/u;

/** Closed wire metadata checks. Filesystem safety and publication remain host-owned. */
export function validateBundleFields(bundle: JsonObject, invalid: Invalid): void {
  fields(
    bundle,
    ["schema", "bundle_id", "task_id", "producer", "layout_schema", "artifacts", "entries", "relations"],
    [],
    "bundle",
    invalid,
  );
  boundedText(bundle.bundle_id, 128, "bundle_id", invalid, IDENTIFIER);
  boundedText(bundle.task_id, 128, "task_id", invalid, IDENTIFIER);
  const producer = fields(
    bundle.producer,
    ["name", "product_version", "machine_protocol"],
    [],
    "producer",
    invalid,
  );
  boundedText(producer.product_version, 64, "product_version", invalid);
  if (bundle.schema !== "docwen.artifact_bundle.v3" || producer.name !== "DocWen" ||
    producer.machine_protocol !== "docwen.machine.v2" ||
    (bundle.layout_schema !== "docwen.artifact_layout.v1" && bundle.layout_schema !== "docwen.document_node.v1")) {
    throw invalid("Invalid Bundle identity.");
  }
  for (const collection of ["artifacts", "entries", "relations"]) {
    if (!Array.isArray(bundle[collection])) throw invalid(`Artifact Bundle ${collection} must be an array.`);
  }
  for (const raw of bundle.artifacts as unknown[]) {
    const artifact = fields(
      raw,
      [
        "artifact_id",
        "kind",
        "locator",
        "logical_path",
        "suggested_name",
        "media_type",
        "size_bytes",
        "sha256",
      ],
      [],
      "artifact",
      invalid,
    );
    boundedText(artifact.artifact_id, 128, "artifact_id", invalid, IDENTIFIER);
    boundedText(artifact.locator, 1024, "locator", invalid);
    boundedText(artifact.logical_path, 1024, "logical_path", invalid);
    boundedText(artifact.suggested_name, 255, "suggested_name", invalid);
    if (artifact.kind !== "document" && artifact.kind !== "fragment" && artifact.kind !== "resource") {
      throw invalid("Invalid artifact kind.");
    }
    if (typeof artifact.sha256 !== "string" || !/^[0-9a-f]{64}$/u.test(artifact.sha256) ||
      !natural(artifact.size_bytes) ||
      /(^\/|^[A-Za-z]:|\\|[\r\n\u2028\u2029])/u.test(artifact.locator as string) ||
      /(^\/|^[A-Za-z]:|\\|[\r\n\u2028\u2029]|(?:^|\/)\.\.?(?:$|\/))/u.test(artifact.logical_path as string) ||
      /[\/\\\0]/u.test(artifact.suggested_name as string)) throw invalid("Invalid artifact path, size or SHA-256.");
    boundedText(
      artifact.media_type,
      255,
      "media_type",
      invalid,
      /^[A-Za-z0-9!#$&^_.+-]+\/[A-Za-z0-9!#$&^_.+-]+(?:;.*)?$/u,
    );
  }
  for (const raw of bundle.entries as unknown[]) {
    const entry = fields(raw, ["artifact_id", "role", "ordinal", "preferred"], [], "entry", invalid);
    boundedText(entry.artifact_id, 128, "entry.artifact_id", invalid, IDENTIFIER);
    if (!["primary", "supplementary", "ocr_page", "section", "worksheet", "image", "original"].includes(entry.role as string) ||
      typeof entry.preferred !== "boolean" || !natural(entry.ordinal)) throw invalid("Invalid entry fields.");
  }
  for (const raw of bundle.relations as unknown[]) {
    const relation = fields(
      raw,
      ["type", "source_artifact_id", "target_artifact_id", "role"],
      ["ordinal", "page_fragment", "page_resource"],
      "relation",
      invalid,
    );
    boundedText(relation.source_artifact_id, 128, "source_artifact_id", invalid, IDENTIFIER);
    boundedText(relation.target_artifact_id, 128, "target_artifact_id", invalid, IDENTIFIER);
    if (!["attachment_of", "fragment_of", "resource_of", "derived_from"].includes(relation.type as string) ||
      !["attachment", "ocr_page", "ocr_text", "section", "worksheet", "image", "original", "preview", "source", "manifest"]
        .includes(relation.role as string) || (relation.ordinal !== undefined && !natural(relation.ordinal))) {
      throw invalid("Invalid relation fields.");
    }
    if (Object.hasOwn(relation, "page_fragment")) {
      const page = fields(
        relation.page_fragment,
        ["fragment_kind", "page_index", "page_count", "ocr_status", "source_page"],
        [],
        "page_fragment",
        invalid,
      );
      if (page.fragment_kind !== "page" || !OCR_STATUSES.has(page.ocr_status as string) ||
        ![page.page_index, page.page_count, page.source_page].every(Number.isSafeInteger)) {
        throw invalid("Invalid page fragment fields.");
      }
    }
    if (Object.hasOwn(relation, "page_resource")) {
      const page = fields(relation.page_resource, ["source_page"], [], "page_resource", invalid);
      if (!Number.isSafeInteger(page.source_page)) throw invalid("Invalid page resource fields.");
    }
  }
}

type Page = NonNullable<Relation["page_fragment"]>;
const OCR_STATUSES = new Set([
  "success",
  "no_text",
  "input_missing",
  "unavailable",
  "model_missing",
  "initialization_failed",
  "recognition_failed",
]);

export function natural(value: unknown): value is number {
  return typeof value === "number" && Number.isSafeInteger(value) && value >= 0;
}

function positive(value: unknown): value is number {
  return natural(value) && value > 0;
}

/** Validate physical-page metadata before reading artifact files. */
export function validateBundlePages(bundle: Bundle, invalid: Invalid): void {
  const { artifacts, entries, relations } = bundle;
  function fail(code: string): never {
    throw invalid(`Artifact Bundle physical pages: ${code}.`);
  }
  const byId = new Map(artifacts.map((item) => [item.artifact_id, item]));
  const primary = new Set(
    entries
      .filter((entry) => entry.role === "primary" && byId.get(entry.artifact_id)?.kind === "document")
      .map((entry) => entry.artifact_id),
  );
  const pageByArtifact = new Map<string, Page>();
  const pagesByOwner = new Map<string, Page[]>();
  for (const relation of relations) {
    const isPage = relation.type === "fragment_of" && relation.role === "ocr_page";
    const page = relation.page_fragment;
    if (isPage) {
      if (!page) fail("missing_page_fragment_semantics");
      if (!primary.has(relation.target_artifact_id)) fail("unexpected_page_semantics");
      if (!positive(page.page_index) || !positive(page.page_count) || !positive(page.source_page) ||
        page.page_index > page.page_count || page.source_page > page.page_count) fail("invalid_page_range");
      if (relation.ordinal !== page.page_index - 1) fail("page_ordinal_mismatch");
      pageByArtifact.set(relation.source_artifact_id, page);
      const pages = pagesByOwner.get(relation.target_artifact_id) ?? [];
      pages.push(page);
      pagesByOwner.set(relation.target_artifact_id, pages);
    } else if (page !== undefined) fail("unexpected_page_semantics");
    if (
      relation.page_resource !== undefined &&
      (relation.type !== "resource_of" || !["image", "original", "preview"].includes(relation.role))
    )
      fail("unexpected_page_semantics");
  }
  for (const pages of pagesByOwner.values()) {
    const counts = new Set(pages.map((page) => page.page_count));
    if (counts.size !== 1) fail("page_count_mismatch");
    const count = pages[0]!.page_count;
    if (new Set(pages.map((page) => page.page_index)).size !== pages.length) fail("duplicate_page_index");
    // Each index is already a positive integer <= count; cardinality proves full coverage.
    if (pages.length !== count) fail("incomplete_page_sequence");
    if (new Set(pages.map((page) => page.source_page)).size !== count) fail("page_source_mismatch");
  }
  for (const relation of relations) {
    if (relation.type !== "resource_of" || !["image", "original", "preview"].includes(relation.role))
      continue;
    const resource = relation.page_resource;
    if (resource !== undefined && !positive(resource.source_page))
      fail("invalid_page_range");
    const targetPage = pageByArtifact.get(relation.target_artifact_id);
    if (targetPage) {
      if (!resource || resource.source_page !== targetPage.source_page)
        fail("resource_page_mismatch");
    } else if (
      resource !== undefined &&
      (!primary.has(relation.target_artifact_id) || pagesByOwner.has(relation.target_artifact_id))
    ) {
      fail("resource_page_mismatch");
    }
  }
}
