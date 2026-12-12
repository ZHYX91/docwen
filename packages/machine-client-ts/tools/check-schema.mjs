// Build the reference module in memory. Neither Core schemas nor generated
// declarations belong in the redistributable client.
import assert from "node:assert/strict";
import { normalize } from "node:path";
import { fileURLToPath } from "node:url";
import ts from "typescript";
import { resolve, schemas } from "./schema.mjs";

const { machine, machine_diagnostic_evidence: evidence } = schemas;
const { capability, diagnostic, resourceItem, resourceListResponse } = machine.$defs;
const declarations = [`
import type * as Public from "../dist/index.js";
type Value = null | boolean | string | number | readonly Value[] | Dictionary;
type Dictionary = { readonly [key: string]: Value };
type Expand<T> = T extends object ? string extends keyof T ? T : { [K in keyof T]: Expand<T[K]> } : T;
// Mutual assignability alone misses extra optional keys and readonly drift.
type Exact<A, B> = (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
type Same<A, B> = Exact<A, B> extends true ? Exact<B, A> : false;
type Assert<T extends true> = T;
type JsonValueCheck = Assert<Same<Public.JsonValue, Value>>;
// Keep the comparator honest even if compiler optimizations change.
type ExpectDifference<T extends false> = T;
type ExtraKey = ExpectDifference<Same<Expand<Public.Progress & {readonly extra?: string}>, Expand<Public.Progress>>>;
type WritableKey = ExpectDifference<Same<{id: string}, {readonly id: string}>>;
type UnsafeType = ExpectDifference<Same<any, Public.Bundle>>;
`];

function definition(doc, name) {
  const prefix = Object.keys(schemas).find(key => schemas[key] === doc);
  return prefix + "_" + name;
}

function derive(doc, rule) {
  const child = item => derive(doc, item);
  if (rule.$ref) {
    const [root] = resolve(doc, rule.$ref);
    // The bundle reference sibling repeats the already constant producer protocol.
    return definition(root, rule.$ref.split("#/$defs/")[1] ?? "Root");
  }
  if (rule.oneOf && !rule.properties) return rule.oneOf.map(child).join(" | ");
  if ("const" in rule) return (Array.isArray(rule.const) ? "readonly " : "") + JSON.stringify(rule.const);
  if (rule.enum) return rule.enum.map(value => JSON.stringify(value)).join(" | ");
  if (Array.isArray(rule.type)) return rule.type.map(type => child({ type })).join(" | ");
  if (rule.type === "integer") return "number";
  if (["string", "boolean", "null"].includes(rule.type)) return rule.type;
  if (rule.type === "array") return "ReadonlyArray<" + child(rule.items) + ">";
  assert.equal(rule.type, "object");
  if (rule === schemas.proofread_report.properties.summary) {
    return "Readonly<Partial<Record<proofread_report_issue['rule_key'], " + child(rule.additionalProperties) + ">>>";
  }
  if (!rule.properties) return rule.additionalProperties === false ? "Readonly<Record<string, never>>" : "Dictionary";

  function object(properties, required = rule.required, forbidden = []) {
    const fields = Object.entries(properties).map(([name, value]) =>
      "readonly " + JSON.stringify(name) + (forbidden.includes(name) ? "?: never"
        : (required.includes(name) ? ": " : "?: ") + child(value)));
    return "{ " + fields.join("; ") + " }";
  }
  if (rule === schemas.proofread_report.$defs.issue) {
    // Core's one-to-one source/rule pairs further constrain the two wire enums.
    const { source, rule_key } = rule.properties;
    const fixable = rule.allOf[0].then.properties.source.enum;
    assert.equal(source.enum.length, rule_key.enum.length);
    return source.enum.map((value, index) => object({
      ...rule.properties, source: { const: value }, rule_key: { const: rule_key.enum[index] },
    }, rule.required, fixable.includes(value) ? [] : ["fix"])).join(" | ");
  }
  if (rule === schemas.markdown_resource_bindings.properties.items.items) {
    const choices = rule.oneOf.flatMap(choice => choice.required);
    return choices.map(key => object(rule.properties, [...rule.required, key], choices.filter(k => k !== key))).join(" | ");
  }
  if (rule === schemas.markdown_resource_requests.$defs.request) {
    const [wiki, reference] = rule.allOf;
    const { kind, syntax } = rule.properties;
    const image = { enum: kind.enum.filter(k => !wiki.if.properties.kind.enum.includes(k)) };
    const wikiSyntax = wiki.then.properties.syntax;
    const references = reference.if.properties.syntax;
    const inline = { enum: syntax.enum.filter(s => s !== wikiSyntax.const && !references.enum.includes(s)) };
    const forbidden = reference.else.not.anyOf.flatMap(choice => choice.required);
    assert.deepEqual(forbidden, reference.then.required);
    return [
      object({ ...rule.properties, syntax: wikiSyntax }, rule.required, forbidden),
      object({ ...rule.properties, kind: image, syntax: inline }, rule.required, forbidden),
      object({ ...rule.properties, kind: image, syntax: references }, [...rule.required, ...reference.then.required]),
    ].join(" | ");
  }
  if (rule === diagnostic) {
    const keys = rule.allOf[0].if.anyOf.flatMap(condition => condition.required);
    assert.deepEqual(keys, Object.keys(evidence.properties));
    return object(rule.properties, rule.required, keys) + " | " +
      object(rule.properties, [...rule.required, ...evidence.required]);
  }
  if (rule === capability) {
    const [{ if: condition, then }] = rule.allOf;
    const other = rule.properties.operation.enum.filter(op => op !== then.properties.operation.const);
    return object({ ...rule.properties, ...then.properties }) + " | " +
      object({ ...rule.properties, operation: { enum: other } }, rule.required, condition.required);
  }
  if (rule === resourceListResponse.properties.result) {
    // Core only mandates the template correlation in JSON Schema. The client
    // additionally narrows the other three item kinds in resourceList().
    const items = { formats: 0, optimizations: 1, "numbering-schemes": 2, templates: 3 };
    return rule.properties.kind.enum.map(kind =>
      object({ kind: { const: kind }, resources: { type: "array", items: resourceItem.oneOf[items[kind]] } })
    ).join(" | ");
  }
  return object(rule.properties);
}

for (const doc of Object.values(schemas)) {
  for (const [name, rule] of Object.entries({ Root: doc, ...doc.$defs })) {
    declarations.push(`type ${definition(doc, name)} = ${derive(doc, rule)};`);
  }
}

function compare(actual, expected) {
  declarations.push(`// ${actual}
type Check${declarations.length} = Assert<Same<Expand<${actual}>, Expand<${expected}>>>;`);
}

const query = [];
const methods = machine.$defs.initializeResponse.properties.result.properties.methods.const;
for (const method of methods) {
  const stem = method.replace(/\/(.)/, (_, ch) => ch.toUpperCase());
  const request = stem + "Request";
  const response = method.startsWith("gui/") ? "guiResponse" : stem + "Response";
  assert.equal(machine.$defs[request].properties.method.const, method);
  assert(machine.$defs[response].properties.result);
  declarations.push(`type Pair${stem} = [machine_${request}, machine_${response}];`);
  if (method === "initialize" || method.startsWith("gui/") || method.startsWith("task/")) continue;
  const literal = JSON.stringify(method);
  query.push(literal);
  compare("Public.Params<" + literal + ">", "Pair" + stem + "[0]['params']");
  compare("Public.ResultOf<" + literal + ">", "Pair" + stem + "[1]['result']");
}
compare("Public.ReadMethod", query.join(" | "));
compare("Public.View", "`${machine_protocolDescriptor['major']}.${machine_protocolDescriptor['minor']}`");
compare("Public.SessionOptions['client']", "machine_peer");
compare("Public.ServerIdentity", "Omit<machine_peer, 'name'> & {readonly name: artifact_bundle_producer['name']}");
compare("Public.Plan", "machine_taskPlanResponse['result']");
compare("Public.PlanInput['inputs']", "machine_taskPlanRequest['params']['inputs']");
compare("Public.PlanInput['options']", "machine_taskPlanRequest['params']['options']");
compare("Public.Progress", "machine_taskProgressNotification['params']");
compare("Public.StagedBundle['metrics']", "machine_metrics");
compare("Public.MarkdownAnalysis", "markdown_resource_requests_Root & {readonly analysis_sha256: string}");
for (const [name, reference] of Object.entries({
  JsonObject: "Dictionary", InputRole: "machine_inputHandle['role']",
  Diagnostic: "machine_diagnostic", Span: "machine_diagnostic_evidence_range",
  Capability: "machine_capability", InputHandle: "machine_inputHandle", OutputShape: "machine_outputShape",
  Artifact: "artifact_bundle_artifact", Entry: "artifact_bundle_entry", Relation: "artifact_bundle_relation",
  Bundle: "artifact_bundle_Root",
  ProofreadPosition: "proofread_report_position", ProofreadFix: "proofread_report_fix",
  ProofreadIssue: "proofread_report_issue", ProofreadReport: "proofread_report_Root",
  ProofreadChecks: "proofread_report_Root['checks_enabled']",
  SourceSegment: "markdown_resource_requests_segment",
  MarkdownResourceRequest: "markdown_resource_requests_request",
  MarkdownBinding: "markdown_resource_bindings_Root['items'][number]",
  MarkdownBindings: "markdown_resource_bindings_Root",
})) compare("Public." + name, reference);

const path = fileURLToPath(new URL("./reference.ts", import.meta.url));
const options = {
  module: ts.ModuleKind.NodeNext, target: ts.ScriptTarget.ES2022, strict: true,
  types: [], exactOptionalPropertyTypes: true, noEmit: true,
};
const host = ts.createCompilerHost(options);
const read = host.readFile;
const canonical = file => host.getCanonicalFileName(normalize(file));
host.readFile = file => canonical(file) === canonical(path) ? declarations.join("\n") : read(file);
const program = ts.createProgram([path], options, host);
assert(program.getSourceFile(path));
const errors = ts.getPreEmitDiagnostics(program);
if (errors.length) throw new Error(ts.formatDiagnosticsWithColorAndContext(errors, host));
console.log("Checked Machine declarations and " + methods.length + " request/response pairs.");
