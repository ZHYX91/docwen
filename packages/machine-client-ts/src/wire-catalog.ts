import { validateSlots } from "./wire-slots.js";
import { diagnostics } from "./bundle.js";
import type { Capability, InputHandle, JsonObject, View } from "./types.js";
import { analyze, bound, validateSchema } from "./wire-options.js";
import { array, check, distinct, enumeration, identifier, object, strings, text, uint, validateLogicalPath } from "./wire-values.js";

const roles = "source linked_resource bibliography citation_style neutral_document numbering_export_plan";
const kinds = "document resource";
export const resources = "formats optimizations templates numbering-schemes";

export function locator(value: unknown): void {
  const location = object(value, "kind path");
  const path = text(location.path, 1, 32767);
  check(location.kind === "local_path" && !path.includes("\0") && /^(?:\/|[A-Za-z]:[\\/]|\\\\)/u.test(path));
}

export function input(value: unknown): InputHandle {
  const item = object(value, "input_id locator kind role logical_path media_type size_bytes sha256");
  identifier(item.input_id);
  locator(item.locator);
  enumeration(item.kind, kinds);
  enumeration(item.role, roles);
  validateLogicalPath(item.logical_path);
  text(item.media_type, 3, 255);
  uint(item.size_bytes);
  check(/^[0-9a-f]{64}$/u.test(text(item.sha256)));
  return item as InputHandle;
}

function outputShape(value: unknown): void {
  const shape = object(value, "cardinality artifact_kinds relation_types atomic_bundle", "relation_payloads");
  enumeration(shape.cardinality, "one many");
  strings(shape.artifact_kinds, 1, "document fragment resource");
  strings(shape.relation_types, 0, "attachment_of fragment_of resource_of derived_from");
  if (shape.relation_payloads !== undefined) strings(shape.relation_payloads, 0, "page_fragment page_resource");
  check(shape.atomic_bundle === true);
}

export function capability(value: unknown, view: View): Capability {
  const item = object(value, "capability_id operation input_shape output_media_types output_shape options_schema availability",
    "dependencies limitations optimization_id");
  const id = identifier(item.capability_id);
  enumeration(item.operation, "convert render inspect validate transform merge");
  enumeration(item.availability, "available limited unavailable");
  if (item.optimization_id !== undefined) {
    identifier(item.optimization_id);
    check(item.operation === "transform");
  }
  const shape = object(item.input_shape, "slots undeclared_roles");
  check(shape.undeclared_roles === "reject");
  distinct(array(shape.slots, 1).map(value => {
    const slot = object(value, "role kind media_types min_items", "max_items");
    enumeration(slot.kind, kinds);
    distinct(array(slot.media_types, 1).map(type => text(type, 3, 255)));
    const min = uint(slot.min_items);
    if (slot.max_items !== undefined) check(uint(slot.max_items, 1) >= min);
    return enumeration(slot.role, roles);
  }));
  distinct(array(item.output_media_types, 1).map(type => text(type, 3)));
  outputShape(item.output_shape);
  validateSchema(item.options_schema);
  if (item.dependencies !== undefined) distinct(array(item.dependencies).map(value => {
    const dependency = object(value, "dependency_id required available");
    check(typeof dependency.required === "boolean" && typeof dependency.available === "boolean");
    return identifier(dependency.dependency_id);
  }));
  if (item.limitations !== undefined) diagnostics(item.limitations, []);
  const result = item as Capability;
  if (id === "convert.markdown.to_docx") {
    validateSlots(result);
    const properties = object(result.options_schema.properties ?? {});
    for (const key of ["remove_numbering", "add_numbering", "numbering_scheme", "heading_numbering_render_mode"]) {
      check(!Object.hasOwn(properties, key));
    }
  } else {
    const slots = result.input_shape.slots;
    check(slots.some(slot => slot.role === "source" && slot.min_items >= 1));
    check(slots.every(slot => slot.role === "source" || slot.kind === "resource"));
  }
  if (id !== bound && id !== analyze) {
    const keys = object(result.options_schema.properties ?? {});
    check(!Object.hasOwn(keys, "resource_bindings") && !Object.hasOwn(keys, "source_segments"));
  } else {
    const schema = result.options_schema;
    const required = strings(schema.required);
    const keys = ["markdown_extensions", "source_segments", "template_name"];
    if (id === bound) keys.push("resource_bindings");
    check(required.length === keys.length && keys.every(key => required.includes(key)));
    const allowed = new Set([...keys, "locale", "heading_merge_mode", "remove_numbering", "add_numbering",
      "numbering_scheme", "heading_numbering_render_mode"]);
    if (id === bound) allowed.add("proofread");
    check(Object.keys(object(schema.properties)).every(key => allowed.has(key)));
    check(view === "2.1" && item.operation === (id === analyze ? "inspect" : "convert"));
    validateSlots(result);
    const output = result.output_shape;
    check(output.cardinality === "one" && output.artifact_kinds.length === 1 && output.artifact_kinds[0] === "document" &&
      !output.relation_types.length && !output.relation_payloads?.length && result.output_media_types.length === 1 &&
      result.output_media_types[0] === (id === analyze ? "application/vnd.docwen.markdown-resource-requests+json" :
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"));
  }
  return result;
}

export function validateInputs(value: unknown, cap: Capability): readonly InputHandle[] {
  validateSlots(cap);
  check(cap.availability !== "unavailable" && !cap.dependencies?.some(dep => dep.required && !dep.available));
  const inputs = array(value, 1).map(input);
  distinct(inputs.map(item => item.input_id));
  distinct(inputs.map(item => item.logical_path));
  const slots = cap.input_shape.slots;
  const media = new Map(slots.map(slot => [slot.role, new Set(slot.media_types)]));
  for (const item of inputs) {
    if (cap.capability_id === "convert.markdown.to_docx") check(item.size_bytes >= 1 && item.size_bytes <= 8 * 1024 * 1024);
    const slot = slots.find(entry => entry.role === item.role);
    check(slot && slot.kind === item.kind && media.get(item.role)?.has(item.media_type));
  }
  for (const slot of slots) {
    const count = inputs.filter(item => item.role === slot.role).length;
    check(count >= slot.min_items && count <= (slot.max_items ?? Infinity));
  }
  return inputs;
}

export function resourceList(result: JsonObject, params: JsonObject): void {
  object(result, "kind resources");
  const kind = enumeration(result.kind, resources);
  check(kind === params.kind);
  distinct(array(result.resources).map(value => {
    if (kind === "formats") {
      const item = object(value, "id category available routes");
      text(item.category);
      check(typeof item.available === "boolean");
      distinct(array(item.routes).map(value => {
        const route = object(value, "id source target operation action available state options");
        text(route.source);
        text(route.target);
        enumeration(route.operation, "conversion action");
        check(typeof route.available === "boolean" && (route.action === null || typeof route.action === "string"));
        text(route.state);
        strings(route.options);
        return identifier(route.id);
      }));
      return identifier(item.id);
    }
    const keys = kind === "templates" ? " target origin is_default" : kind === "optimizations" ? " scopes" : "";
    const item = object(value, "id name description" + keys);
    text(item.name, 0);
    text(item.description, 0);
    const id = identifier(item.id);
    if (kind === "templates") {
      const target = enumeration(item.target, "docx xlsx");
      check(params.target === undefined || params.target === target);
      check(id.startsWith("template." + target + ".") && /^template\.(docx|xlsx)\.[0-9a-f]{64}$/u.test(id));
      enumeration(item.origin, "builtin custom");
      check(typeof item.is_default === "boolean");
    }
    if (kind === "optimizations") strings(item.scopes);
    return id;
  }));
}

/** Filter a discovered catalog for supported input shapes and option syntax.
 * The host still checks current availability, operation policy and user authority. */
export function supportsCapability(item: Capability): boolean {
  try {
    validateSlots(item);
    validateSchema(item.options_schema, true);
    return true;
  } catch {
    return false;
  }
}
