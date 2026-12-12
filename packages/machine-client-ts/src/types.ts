/** Plain wire values. Host resources never appear inside these objects. */
export type JsonValue = null | boolean | number | string | readonly JsonValue[] | JsonObject;
export type JsonObject = { readonly [key: string]: JsonValue };
export type View = "2.0" | "2.1";
export type ServerIdentity = { readonly name: "DocWen"; readonly version: string };
export type Span = { readonly start: number; readonly end: number };

export type InputRole =
  | "source" | "linked_resource" | "bibliography" | "citation_style"
  | "neutral_document" | "numbering_export_plan";
export type InputHandle = {
  readonly input_id: string;
  readonly locator: { readonly kind: "local_path"; readonly path: string };
  readonly kind: "document" | "resource";
  readonly role: InputRole;
  readonly logical_path: string;
  readonly media_type: string;
  readonly size_bytes: number;
  readonly sha256: string;
};

type SourceEvidence = {
  readonly evidence_schema: "docwen.machine.diagnostic_evidence.v1";
  readonly source: {
    readonly input_id: string;
    readonly sha256: string;
    readonly encoding: "utf-8";
    readonly coordinate_system: "unicode_code_point";
    readonly offset_base: 0;
    readonly range_end: "exclusive";
  };
  readonly range: Span;
  readonly related_ranges?: readonly Span[];
  readonly fixes?: readonly {
    readonly fix_id: string;
    readonly edits: readonly { readonly range: Span; readonly replacement: string }[];
  }[];
};

export type Diagnostic = {
  readonly severity: "info" | "warning" | "error";
  readonly code: string;
  readonly message: string;
  readonly artifact_id?: string;
} & (SourceEvidence | { readonly [K in keyof SourceEvidence]?: never });

export type Artifact = {
  readonly artifact_id: string;
  readonly kind: "document" | "fragment" | "resource";
  readonly locator: string;
  readonly logical_path: string;
  readonly suggested_name: string;
  readonly media_type: string;
  readonly size_bytes: number;
  readonly sha256: string;
};
export type Entry = {
  readonly artifact_id: string;
  readonly role: "primary" | "supplementary" | "ocr_page" | "section" | "worksheet" | "image" | "original";
  readonly ordinal: number;
  readonly preferred: boolean;
};
export type Relation = {
  readonly type: "attachment_of" | "fragment_of" | "resource_of" | "derived_from";
  readonly source_artifact_id: string;
  readonly target_artifact_id: string;
  readonly role: "attachment" | "ocr_page" | "ocr_text" | "section" | "worksheet"
    | "image" | "original" | "preview" | "source" | "manifest";
  readonly ordinal?: number;
  readonly page_fragment?: {
    readonly fragment_kind: "page";
    readonly page_index: number;
    readonly page_count: number;
    readonly ocr_status: "success" | "no_text" | "input_missing" | "unavailable"
      | "model_missing" | "initialization_failed" | "recognition_failed";
    readonly source_page: number;
  };
  readonly page_resource?: { readonly source_page: number };
};
export type Bundle = {
  readonly schema: "docwen.artifact_bundle.v3";
  readonly bundle_id: string;
  readonly task_id: string;
  readonly producer: {
    readonly name: "DocWen";
    readonly product_version: string;
    readonly machine_protocol: "docwen.machine.v2";
  };
  readonly layout_schema: "docwen.artifact_layout.v1" | "docwen.document_node.v1";
  readonly artifacts: readonly Artifact[];
  readonly entries: readonly Entry[];
  readonly relations: readonly Relation[];
};

export type OutputShape = {
  readonly cardinality: "one" | "many";
  readonly artifact_kinds: readonly Artifact["kind"][];
  readonly relation_types: readonly Relation["type"][];
  readonly relation_payloads?: readonly ("page_fragment" | "page_resource")[];
  readonly atomic_bundle: true;
};
export type Capability = {
  readonly capability_id: string;
  readonly input_shape: {
    readonly slots: readonly {
      readonly role: InputRole;
      readonly kind: InputHandle["kind"];
      readonly media_types: readonly string[];
      readonly min_items: number;
      readonly max_items?: number;
    }[];
    readonly undeclared_roles: "reject";
  };
  readonly output_media_types: readonly string[];
  readonly output_shape: OutputShape;
  readonly options_schema: JsonObject;
  readonly availability: "available" | "limited" | "unavailable";
  readonly dependencies?: readonly {
    readonly dependency_id: string;
    readonly required: boolean;
    readonly available: boolean;
  }[];
  readonly limitations?: readonly Diagnostic[];
} & (
  | { readonly operation: "transform"; readonly optimization_id?: string }
  | { readonly operation: "convert" | "render" | "inspect" | "validate" | "merge"; readonly optimization_id?: never }
);

type NamedResource = { readonly id: string; readonly name: string; readonly description: string };
type ResourceItems = {
  "templates": NamedResource & {
    readonly target: "docx" | "xlsx";
    readonly origin: "builtin" | "custom";
    readonly is_default: boolean;
  };
  "optimizations": NamedResource & { readonly scopes: readonly string[] };
  "numbering-schemes": NamedResource;
  "formats": {
    readonly id: string;
    readonly category: string;
    readonly available: boolean;
    readonly routes: readonly {
      readonly id: string;
      readonly source: string;
      readonly target: string;
      readonly operation: "conversion" | "action";
      readonly action: string | null;
      readonly available: boolean;
      readonly state: string;
      readonly options: readonly string[];
    }[];
  };
};
type ResourceResult = {
  [K in keyof ResourceItems]: { readonly kind: K; readonly resources: readonly ResourceItems[K][] }
}[keyof ResourceItems];

type ReadParams = {
  "capability/list": Readonly<Record<string, never>>;
  "health/check": Readonly<Record<string, never>>;
  "resource/list": { readonly kind: keyof ResourceItems; readonly target?: string; readonly locale?: string };
  "file/inspect": { readonly input: InputHandle };
};
type ReadResults = {
  "capability/list": { readonly capabilities: readonly Capability[] };
  "health/check": {
    readonly all_ok: boolean;
    readonly checks: readonly {
      readonly id: string;
      readonly kind: string;
      readonly label: string;
      readonly status: "ok" | "fail";
      readonly reason: string | null;
    }[];
  };
  "file/inspect": {
    readonly file_path: string;
    readonly size_bytes: number;
    readonly content_sha256: string;
    readonly decision: string;
    readonly supported_actions: readonly string[];
    readonly declared_format: string;
    readonly detected_format: string;
    readonly warning_code: string;
    readonly reason_code: string;
    readonly workflow_category: string;
  };
  "resource/list": ResourceResult;
};
export type ReadMethod = keyof ReadParams;
export type Params<M extends ReadMethod> = ReadParams[M];
export type ResultOf<M extends ReadMethod> = ReadResults[M];

export type ExitStatus = { readonly code: number | null; readonly signal: string | null };

/** Adapters drain ownership records separately and retain authority until confirmed stopped. */
export interface Owner {
  readonly ready: Promise<void>;
  readonly stdout: AsyncIterable<Uint8Array>;
  readonly stderr: AsyncIterable<Uint8Array>;
  readonly exit: Promise<ExitStatus>;
  write(frame: Uint8Array): Promise<void>;
  endInput(): Promise<void>;
  terminate(): Promise<void>;
  confirmStopped(signal: AbortSignal): Promise<boolean>;
}

/** The host retains the private copy. The opaque handle is never sent over stdio. */
export type Capture = {
  readonly identity: string;
  readonly bytes: number;
  readonly sha256: string;
  readonly handle: object;
};
export interface Stage {
  readonly root: string;
  checkEmpty(signal: AbortSignal): Promise<void>;
  capture(locator: string, maxBytes: number, signal: AbortSignal): Promise<Capture>;
}

export type PlanInput = {
  readonly capability: Capability;
  readonly inputs: readonly InputHandle[];
  readonly options: JsonObject;
};
export type Plan = {
  readonly plan_id: string;
  readonly capability_id: string;
  readonly effective_options: JsonObject;
  readonly output_shape: OutputShape;
  readonly warnings: readonly Diagnostic[];
  readonly limitations: readonly Diagnostic[];
  readonly requires_confirmation: boolean;
};
export type Decision = "confirmed" | "authorized";
export type Progress = {
  readonly task_id: string;
  readonly sequence: number;
  readonly phase: "conversion";
  readonly unit: "percent";
  readonly total: 100;
  readonly completed: number;
  readonly message?: string;
};
export type ProgressSink = (progress: Progress) => void;
export type StagedBundle = {
  readonly bundle: Bundle;
  readonly captures: ReadonlyMap<string, Capture>;
  readonly diagnostics: readonly Diagnostic[];
  readonly metrics: { readonly duration_ms: number; readonly input_bytes: number; readonly output_bytes: number };
};

export interface Session {
  readonly server: ServerIdentity;
  query<M extends ReadMethod>(method: M, params: Params<M>): Promise<ResultOf<M>>;
  plan(request: PlanInput, stage: Stage): Promise<Plan>;
  execute(plan: Plan, decision: Decision, progress?: ProgressSink): Promise<StagedBundle>;
}

export type BundleLimits = {
  readonly artifacts: number;
  readonly entries: number;
  readonly relations: number;
  readonly artifactBytes: number;
  readonly totalBytes: number;
};
export interface SessionOptions {
  readonly view: View;
  readonly client: { readonly name: string; readonly version: string };
  readonly signal: AbortSignal;
  /** Absolute deadline in milliseconds in the same monotonic timebase as now(). */
  readonly deadline: number;
  readonly queryTimeoutMs: number;
  readonly cancelGraceMs: number;
  readonly closeTimeoutMs: number;
  readonly terminateTimeoutMs: number;
  readonly stderrBytes: number;
  readonly limits: BundleLimits;
  now(): number;
  /** Transfer ownership synchronously. Put asynchronous startup in Owner.ready.
   * A launcher that throws retains responsibility for every partially started resource. */
  start(signal: AbortSignal): Owner;
  acceptsVersion(version: string): boolean;
  recheck(request: PlanInput, signal: AbortSignal): Promise<void>;
  /** Unicode code points in the exact UTF-8 snapshot verified against the input digest. */
  sourceLength?(input: InputHandle): number;
}
