// Graph and portable paths adapted from DocWen for OpenClaw, MIT, Copyright (c) 2026 ZhengYX.
import { isJsonObject, natural, validateBundleFields, validateBundlePages } from "./bundle-metadata.js";
import type { Artifact, Bundle, BundleLimits, Relation } from "./types.js";

export function invalid(message: string): Error {
  return Object.assign(new Error(message), { code: "invalid_bundle", validation: "invalid_semantic" });
}

export function limit(): never {
  throw Object.assign(new Error("Artifact Bundle exceeds the allowed limit."), { code: "bundle_limit" });
}

function schemaError(message: string): Error {
  return Object.assign(invalid(message), { validation: "invalid_schema" });
}

function relative(path: string): boolean {
  return !/[\\:\0\r\n\u2028\u2029]/u.test(path) &&
    path.split("/").every(part => part !== "" && part !== "." && part !== "..");
}

function artifacts(bundle: Bundle, limits: BundleLimits): Map<string, Artifact> {
  const byId = new Map<string, Artifact>();
  const locators = new Set<string>();
  const paths = new Set<string>();
  let remaining = limits.totalBytes;
  for (const item of bundle.artifacts) {
    const { artifact_id, locator, logical_path, suggested_name, size_bytes } = item;
    if (size_bytes > limits.artifactBytes || size_bytes > remaining) limit();
    remaining -= size_bytes;
    if (!relative(locator) || !relative(logical_path) || !relative(suggested_name) || suggested_name.includes("/")) {
      throw invalid("Invalid artifact path or suggested name.");
    }
    if (bundle.layout_schema === "docwen.document_node.v1" && item.media_type === "text/markdown") {
      const parts = logical_path.split("/");
      const file = parts.pop()!;
      if (file.slice(-3).toLowerCase() !== ".md" || parts.at(-1) !== file.slice(0, -3)) {
        throw invalid("Markdown document nodes must use X/X.md logical paths.");
      }
    }
    if (byId.has(artifact_id) || locators.has(locator) || paths.has(logical_path)) {
      throw invalid("Duplicate artifact ID, locator or logical path.");
    }
    byId.set(artifact_id, item);
    locators.add(locator);
    paths.add(logical_path);
  }
  return byId;
}

const roles: Record<Relation["type"], readonly string[]> = {
  attachment_of: ["attachment"],
  fragment_of: ["ocr_page", "ocr_text", "section", "worksheet"],
  resource_of: ["image", "original", "preview", "worksheet", "manifest"],
  derived_from: ["source", "original"],
};

function relations(bundle: Bundle, byId: Map<string, Artifact>, roots: Set<string>, preferred?: string): void {
  const owners = new Set<string>();
  const slots = new Set<string>();
  const edges = new Map([...byId.keys()].map(id => [id, {
    neighbors: new Set<string>(), targets: new Set<string>(), incoming: 0,
  }]));
  for (const relation of bundle.relations) {
    const { type, role, source_artifact_id: from, target_artifact_id: to, ordinal } = relation;
    const source = byId.get(from);
    const target = byId.get(to);
    if (!source || !target || from === to || typeof type !== "string" ||
      !Object.hasOwn(roles, type) || !roles[type].includes(role)) {
      throw invalid("Invalid Bundle relation endpoints, type or role.");
    }
    const manifest = role === "manifest" && source.media_type === "application/vnd.docwen.document-node+json" &&
      source.suggested_name === "docwen-node.json" && preferred === to;
    if ((type === "attachment_of" && (source.kind !== "document" || target.kind !== "document")) ||
        (type === "fragment_of" && (source.kind !== "fragment" || target.kind !== "document")) ||
        (type === "resource_of" && (source.kind !== "resource" || (target.kind === "resource" && !manifest)))) {
      throw invalid("Incompatible Bundle relation kinds.");
    }
    if (type !== "derived_from") {
      if (roots.has(from) || owners.has(from)) throw invalid("Invalid structural owner.");
      owners.add(from);
    }
    if (ordinal !== undefined || type === "attachment_of" || type === "fragment_of") {
      if (!natural(ordinal)) throw invalid("Missing or invalid relation ordinal.");
      if (role !== "ocr_page") {
        const key = [type, to, ordinal].join("\0");
        if (slots.has(key)) throw invalid("Duplicate relation ordinal.");
        slots.add(key);
      }
    }
    const start = edges.get(from)!;
    const end = edges.get(to)!;
    start.neighbors.add(to);
    end.neighbors.add(from);
    if (!start.targets.has(to)) {
      start.targets.add(to);
      end.incoming++;
    }
  }
  // Iterate rather than recursing through potentially long user-provided chains.
  const ready = [...edges.values()].filter(vertex => vertex.incoming === 0);
  for (const vertex of ready) {
    for (const id of vertex.targets) {
      const next = edges.get(id)!;
      if (--next.incoming === 0) ready.push(next);
    }
  }
  if (ready.length !== edges.size) throw invalid("Cyclic Bundle relation.");
  const reachable = new Set(roots);
  for (const id of reachable) {
    for (const neighbor of edges.get(id)!.neighbors) reachable.add(neighbor);
  }
  if (reachable.size !== edges.size) throw invalid("Unreachable artifact.");
}

export function validateGraph(raw: unknown, limits: BundleLimits): Bundle {
  if (!isJsonObject(raw)) throw schemaError("Missing Bundle.");
  for (const key of ["artifacts", "entries", "relations"] as const) {
    const list = raw[key];
    if (!Array.isArray(list) || (key !== "relations" && !list.length)) throw schemaError("Invalid Bundle collection.");
    if (!natural(limits[key]) || list.length > limits[key]) limit();
  }
  if (!natural(limits.totalBytes) || !natural(limits.artifactBytes)) limit();
  validateBundleFields(raw, schemaError);
  const bundle = raw as Bundle;
  const byId = artifacts(bundle, limits);
  const roots = new Set<string>();
  const ordinals = new Set<number>();
  let preferred: string | undefined;
  for (const { artifact_id, ordinal, role, preferred: selected } of bundle.entries) {
    const entry = byId.get(artifact_id);
    if (!entry || roots.has(artifact_id) || ordinals.has(ordinal) || (selected && preferred !== undefined) ||
      (role === "ocr_page" && entry.kind !== "fragment") || (role === "section" && entry.kind === "resource") ||
      (role === "image" && entry.kind !== "resource")) throw invalid("Invalid Bundle entry.");
    if (selected) preferred = artifact_id;
    roots.add(artifact_id);
    ordinals.add(ordinal);
  }
  relations(bundle, byId, roots, preferred);
  validateBundlePages(bundle, invalid);
  return bundle;
}
