// Development only. Never read schemas from an RPC peer or include Core data in dist.
import assert from "node:assert/strict";
import { hash } from "node:crypto";
import { readFileSync } from "node:fs";
import { isDeepStrictEqual } from "node:util";

export function readContract(path) {
  return JSON.parse(readFileSync(new URL("../../../contracts/" + path, import.meta.url), "utf8"));
}

// Pin the reviewed vocabulary and all constraints, including those erased by TS
// (bounds, patterns, uniqueness, oneOf exclusivity, and conditional refinements).
// Review both projections and the runtime guards before updating these digests.
const reviewed = {
  proofread_report: "00aa06ef85108d4abfb8fd81a188352714dfa2dcbe4c535f325d28b8124e3951",
  machine: "5f1bcbb962ffd753aab5463fc43b0621b32c452a65a83beb06aa1486556f65bf",
  artifact_bundle: "bd6950f9841f82e129dd0366a8e78e6146759da0ac3fa14b8855568f4c197e57",
  machine_diagnostic_evidence: "c56af570c97476fac4971447ac8248e383df9552f6149572c2b655380b544141",
  markdown_resource_requests: "bd9c02ab86f2c9e1b4fc143217f082d3da957857c8c80383fe99b3e77205b931",
  markdown_resource_bindings: "93dfb34bfaf35ff162a22f545ce5a3da1a12a9d49b7523259ddd1e2655181817",
};

export const manifest = readContract("conformance-manifest.json");
export function checkSchema(name, schema) {
  assert.equal(schema.$schema, "https://json-schema.org/draft/2020-12/schema");
  assert.equal(hash("sha256", JSON.stringify(schema)), reviewed[name], "Review schema change in " + name);
}

export const schemas = Object.fromEntries(Object.keys(reviewed).map(name => {
  const entries = manifest.schemas.filter(entry => entry.name === name);
  assert.equal(entries.length, 1);
  const [{ id, path }] = entries;
  assert.match(path, /^schemas\/docwen\.[a-z_.0-9]+\.schema\.json$/);
  const schema = readContract(path);
  checkSchema(name, schema);
  assert.equal(schema.$id, id);
  return [name, schema];
}));

export function resolve(root, ref) {
  const match = /^([^#]+)?(?:#\/\$defs\/(\w+))?$/.exec(ref);
  assert(match && ref, "Unsupported reference " + ref);
  const [, id, name] = match;
  const doc = id ? Object.values(schemas).find(item => item.$id === id) : root;
  assert(doc && (!name || Object.hasOwn(doc.$defs, name)), "Unknown reference " + ref);
  return [doc, name ? doc.$defs[name] : doc];
}

// Draft 2020-12 subset used by the pinned schemas. Input is parsed JSON.
// Evaluate siblings of $ref as well as the target, in their own document scope.
export function matches(root, value, rule = root) {
  if (rule.$ref) {
    const [doc, target] = resolve(root, rule.$ref);
    if (!matches(doc, value, target)) return false;
  }
  const accepts = sub => matches(root, value, sub);
  if (rule.oneOf && rule.oneOf.filter(accepts).length !== 1) return false;
  if (rule.anyOf && !rule.anyOf.some(accepts)) return false;
  if (rule.allOf && !rule.allOf.every(accepts)) return false;
  if (rule.not && accepts(rule.not)) return false;
  if (rule.if) {
    const branch = accepts(rule.if) ? rule.then : rule.else;
    if (branch && !accepts(branch)) return false;
  }
  if (Object.hasOwn(rule, "const") && !isDeepStrictEqual(rule.const, value)) return false;
  if (rule.enum && !rule.enum.includes(value)) return false;
  const type = value === null ? "null" : Array.isArray(value) ? "array" : typeof value;
  if (rule.type && ![rule.type].flat().some(t => t === type || (t === "integer" && Number.isInteger(value)))) return false;
  if (type === "object") {
    if (rule.required?.some(key => !Object.hasOwn(value, key))) return false;
    return Object.entries(value).every(([key, item]) => Object.hasOwn(rule.properties ?? {}, key)
      ? matches(root, item, rule.properties[key])
      : typeof rule.additionalProperties === "object" ? matches(root, item, rule.additionalProperties)
      : rule.additionalProperties !== false);
  }
  if (type === "array") {
    if (value.length < rule.minItems || value.length > rule.maxItems) return false;
    // All uniqueItems constraints here are on scalar lists.
    if (rule.uniqueItems && new Set(value).size !== value.length) return false;
    return !rule.items || value.every(item => matches(root, item, rule.items));
  }
  if (type === "string") {
    const length = [...value].length;
    if (length < rule.minLength || length > rule.maxLength) return false;
    return !rule.pattern || new RegExp(rule.pattern, "u").test(value);
  }
  return type !== "number" || !(value < rule.minimum || value > rule.maximum);
}
