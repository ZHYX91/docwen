export class TextError extends Error {
  constructor(readonly code: "source_identity" | "source_limit" | "source_encoding"
    | "source_range" | "source_segments" | "invalid_diagnostic") {
    super(code);
    this.name = "TextError";
  }
}

type ErrorCode = "markdown_analysis_limit" | "markdown_bindings_limit" | "invalid_markdown_analysis"
  | "markdown_source_mismatch" | "markdown_policy_mismatch" | "invalid_markdown_bindings";

export class MarkdownError extends Error {
  constructor(readonly code: ErrorCode) {
    super(code);
    this.name = "MarkdownError";
  }
}

export class ProofreadError extends Error {
  constructor(readonly code: "invalid_proofread_report" | "proofread_source_mismatch" | "proofread_report_limit") {
    super(code);
    this.name = "ProofreadError";
  }
}
