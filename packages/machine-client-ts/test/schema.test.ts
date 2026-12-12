import type { Capability, Diagnostic } from "@zhyx91/docwen-machine-client";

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
