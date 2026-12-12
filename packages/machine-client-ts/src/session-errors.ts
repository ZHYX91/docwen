import { MarkdownError, ProofreadError, TextError } from "./data-errors.js";
import { FrameError } from "./json.js";
import type { Diagnostic, JsonObject, Span } from "./types.js";

export type Category = "startup" | "permission" | "negotiation" | "protocol" | "rpc" | "task" |
  "cancelled" | "timeout" | "limit" | "integrity" | "ownership" | "transport" | "host" | "busy";
export type Terminal = "completed" | "failed" | "cancelled" | "unconfirmed";
export type CloseReport = {
  readonly eof: boolean;
  readonly stderrEnded: boolean;
  readonly exited: boolean;
  readonly cleanExit: boolean;
  readonly terminated: boolean;
  readonly stopped: boolean;
  readonly callbacksPending: boolean;
  readonly issues: readonly string[];
};

export type SegmentEvidence = {
  readonly source: NonNullable<Diagnostic["source"]>;
  readonly locations: readonly { readonly segment_id: string; readonly range: Span }[];
};

export class MachineError extends Error {
  readonly name = "MachineError";
  constructor(
    readonly category: Category,
    readonly phase: string,
    readonly code: string,
    readonly retryable = false,
    readonly remoteCategory?: string,
    readonly terminal?: Terminal,
    readonly close?: CloseReport,
    readonly cancellationRequested = false,
    readonly negotiation?: JsonObject,
    readonly segmentEvidence?: SegmentEvidence,
    readonly diagnostics: readonly Diagnostic[] = Object.freeze([]),
  ) {
    super(code);
  }
}

export function fault(error: unknown, phase: string, category: Category = "host"): MachineError {
  if (error instanceof MachineError) return error;
  if (error instanceof MarkdownError || error instanceof TextError || error instanceof ProofreadError) {
    return new MachineError(error.code.endsWith("_limit") ? "limit" : "integrity", phase, error.code);
  }
  if (error instanceof FrameError) {
    return new MachineError(/too_large|depth_limit|number_out_of_range/.test(error.code) ? "limit" : "protocol",
      phase, error.code);
  }
  const code = (error as { code?: unknown } | null)?.code;
  if (code === "EPERM" || code === "EACCES") return new MachineError("permission", phase, "permission_denied");
  if (code === "invalid_bundle" || code === "invalid_diagnostic" || code === "bundle_limit") {
    return new MachineError(code === "bundle_limit" ? "limit" : "integrity", phase, code);
  }
  return new MachineError(category, phase, category + "_error");
}

export function remoteFailure(
  phase: string, detail?: JsonObject, segmentEvidence?: SegmentEvidence, diagnostics?: readonly Diagnostic[],
): MachineError {
  const category = phase === "task/failed" ? "task" : "rpc";
  return new MachineError(category, phase, typeof detail?.code === "string" ? detail.code : category + "_error",
    detail?.retryable === true, typeof detail?.category === "string" ? detail.category : undefined,
    undefined, undefined, false, undefined, segmentEvidence, diagnostics);
}
