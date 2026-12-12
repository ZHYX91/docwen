import type { Capability, Diagnostic, MarkdownBinding, MarkdownResourceRequest } from "@zhyx91/docwen-machine-client";

declare const base: Omit<Capability, "operation" | "optimization_id">;
const plain = { severity: "info", code: "note", message: "Note" } as const;
const range = { start: 0, end: 1 };

export const optimized: Capability = { ...base, operation: "transform", optimization_id: "compact" };
// @ts-expect-error optimization metadata requires a transform
export const conversion: Capability = { ...base, operation: "convert", optimization_id: "compact" };
export const plainDiagnostic: Diagnostic = plain;
// @ts-expect-error range alone does not identify verified source text
export const partial: Diagnostic = { ...plain, range };
// @ts-expect-error related ranges require the primary range and source metadata
export const related: Diagnostic = { ...plain, related_ranges: [range] };

export function primaryRange(item: Diagnostic) {
  if (item.source) return item.range.start;
  return undefined;
}

const mixed = { id: "r1", input_id: "image", href: "https://example.org" };
// @ts-expect-error a binding selects exactly one alternative, even through a variable
export const ambiguous: MarkdownBinding = mixed;
declare const inline: Extract<MarkdownResourceRequest, { syntax: "inline" }>;
const withDefinition = { ...inline, definition_range: range };
// @ts-expect-error only reference images have definition spans
export const misplaced: MarkdownResourceRequest = withDefinition;

const withProjection = { ...inline, reference_prefixes: [] };
// @ts-expect-error even an empty prefix list is forbidden on inline images
export const projectedInline: MarkdownResourceRequest = withProjection;
declare const reference: Omit<Extract<MarkdownResourceRequest, { syntax: "shortcut" | "full" | "collapsed" }>,
  "reference_prefixes" | "definition_prefixes">;
// @ts-expect-error a reference requires both projections
export const incomplete: MarkdownResourceRequest = { ...reference, reference_prefixes: [] };
export const complete: MarkdownResourceRequest = { ...reference, reference_prefixes: [], definition_prefixes: [] };
