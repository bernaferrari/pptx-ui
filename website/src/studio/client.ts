import { type DeckSpec, type DeckPatch, type SourceMapSpec } from "@pptx-ui/core";
import {
  isStudioArtifactDescriptor,
  isStudioCompileResponse,
  isStudioOwnedPptxImportResponse,
  isStudioTemplateArtifactUrl,
  isStudioTemplateExportResponse,
  isStudioTemplateInspectResponse,
  type StudioArtifactDescriptor,
  type StudioCompileRequest,
  type StudioCompileResponse,
  type StudioOwnedPptxImportResponse,
  type StudioTemplateExportRequest,
  type StudioTemplateExportResponse,
  type StudioTemplateInspectResponse,
  type StudioTarget,
} from "pptx-ui/studio-protocol";

export interface StudioClientOptions {
  readonly basePath?: string;
  readonly token?: string | (() => string | undefined);
  readonly timeoutMs?: number;
  readonly fetch?: typeof globalThis.fetch;
}

export interface StudioCompileOptions {
  readonly signal?: AbortSignal;
  readonly strict?: boolean;
  /** Stable editor/draft identity used to isolate compiler scheduling across tabs. */
  readonly documentKey?: string;
}

export type SourceWritebackReason =
  | "NO_SOURCE_MAPPING"
  | "PATH_MISMATCH"
  | "STALE_SOURCE"
  | "DYNAMIC_ID"
  | "COMPONENT_BOUNDARY"
  | "AMBIGUOUS_TARGET"
  | "NON_LITERAL"
  | "VALUE_MISMATCH"
  | "UNSUPPORTED_OPERATION"
  | "UNSUPPORTED_PROP"
  | "PARSE_ERROR"
  | "REVISION_MISMATCH";

export interface SourceWritebackRequest {
  readonly document: DeckSpec;
  readonly sourceMap: SourceMapSpec;
  readonly patch: DeckPatch;
}

export interface SourceWritebackEdit {
  readonly start: number;
  readonly end: number;
  readonly oldText: string;
  readonly newText: string;
  readonly nodeId: string;
  readonly operationIndex: number;
  readonly description: string;
}

export interface SourceWritebackSupported {
  readonly supported: true;
  readonly file: string;
  readonly fileHash: string;
  readonly edits: readonly SourceWritebackEdit[];
  readonly explanation: string;
}

export interface SourceWritebackUnsupported {
  readonly supported: false;
  readonly reason: SourceWritebackReason;
  readonly explanation: string;
  readonly nodeId?: string;
  readonly operationIndex?: number;
}

export type SourceWritebackAnalysis = SourceWritebackSupported | SourceWritebackUnsupported;
export type SourceWritebackPreview =
  | SourceWritebackUnsupported
  | (SourceWritebackSupported & {
      readonly token: string;
      readonly diff: string;
    });
export type SourceWritebackApply =
  | { readonly applied: true; readonly fileHash: string }
  | { readonly applied: false; readonly cancelled: true }
  | { readonly applied: false; readonly reason: "STALE_SOURCE" | "VALIDATION_FAILED"; readonly explanation: string };

export interface GeneratedTsxResponse {
  readonly ok: boolean;
  readonly code: string;
  readonly diagnostics: readonly Readonly<{ code: string; message: string; nodeId?: string; path?: string }>[];
}

export class StudioClientError extends Error {
  readonly kind: "network" | "timeout" | "protocol";
  readonly status?: number;

  constructor(kind: StudioClientError["kind"], message: string, status?: number) {
    super(message);
    this.name = "StudioClientError";
    this.kind = kind;
    if (status !== undefined) this.status = status;
  }
}

function normalizeBasePath(value: string): string {
  const normalized = value.endsWith("/") ? value.slice(0, -1) : value;
  if (normalized !== "/api/studio") {
    throw new Error("Studio basePath must be the root-relative /api/studio path.");
  }
  return normalized;
}

function tokenValue(token: StudioClientOptions["token"]): string | undefined {
  return typeof token === "function" ? token() : token;
}

async function responseJson(response: Response): Promise<unknown> {
  const text = await response.text();
  try {
    return JSON.parse(text) as unknown;
  } catch {
    throw new StudioClientError("protocol", "The local compiler returned invalid JSON.", response.status);
  }
}

function linkedAbortSignal(
  external: AbortSignal | undefined,
  timeoutMs: number,
): {
  readonly signal: AbortSignal;
  readonly timedOut: () => boolean;
  readonly dispose: () => void;
} {
  const controller = new AbortController();
  let timeout = false;
  const onAbort = () => controller.abort(external?.reason);
  if (external?.aborted) controller.abort(external.reason);
  else external?.addEventListener("abort", onAbort, { once: true });
  const timeoutId = globalThis.setTimeout(() => {
    timeout = true;
    controller.abort(new DOMException("Studio request timed out.", "TimeoutError"));
  }, timeoutMs);
  return {
    signal: controller.signal,
    timedOut: () => timeout,
    dispose: () => {
      globalThis.clearTimeout(timeoutId);
      external?.removeEventListener("abort", onAbort);
    },
  };
}

export interface StudioClient {
  compile(document: DeckSpec, target: StudioTarget, options?: StudioCompileOptions): Promise<StudioCompileResponse>;
  health(options?: Pick<StudioCompileOptions, "signal">): Promise<boolean>;
  artifact(descriptor: StudioArtifactDescriptor, options?: Pick<StudioCompileOptions, "signal">): Promise<Blob>;
  importOwnedPptx(file: Blob, options?: Pick<StudioCompileOptions, "signal">): Promise<StudioOwnedPptxImportResponse>;
  inspectTemplate(file: Blob, options?: Pick<StudioCompileOptions, "signal">): Promise<StudioTemplateInspectResponse>;
  exportTemplate(
    templateId: string,
    request: StudioTemplateExportRequest,
    options?: Pick<StudioCompileOptions, "signal">,
  ): Promise<StudioTemplateExportResponse>;
  templateArtifact(url: string, options?: Pick<StudioCompileOptions, "signal">): Promise<Blob>;
  generatedTsx(document: DeckSpec, options?: Pick<StudioCompileOptions, "signal">): Promise<GeneratedTsxResponse>;
  analyzeSourceWriteback(
    request: SourceWritebackRequest,
    options?: Pick<StudioCompileOptions, "signal">,
  ): Promise<SourceWritebackAnalysis>;
  previewSourceWriteback(
    request: SourceWritebackRequest,
    options?: Pick<StudioCompileOptions, "signal">,
  ): Promise<SourceWritebackPreview>;
  applySourceWriteback(
    token: string,
    confirmed: boolean,
    options?: Pick<StudioCompileOptions, "signal">,
  ): Promise<SourceWritebackApply>;
}

function record(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

const writebackReasons = new Set<SourceWritebackReason>([
  "NO_SOURCE_MAPPING",
  "PATH_MISMATCH",
  "STALE_SOURCE",
  "DYNAMIC_ID",
  "COMPONENT_BOUNDARY",
  "AMBIGUOUS_TARGET",
  "NON_LITERAL",
  "VALUE_MISMATCH",
  "UNSUPPORTED_OPERATION",
  "UNSUPPORTED_PROP",
  "PARSE_ERROR",
  "REVISION_MISMATCH",
]);

function isSourceWritebackUnsupported(value: unknown): value is SourceWritebackUnsupported {
  return (
    record(value) &&
    value.supported === false &&
    typeof value.reason === "string" &&
    writebackReasons.has(value.reason as SourceWritebackReason) &&
    typeof value.explanation === "string"
  );
}

function isSourceWritebackSupported(value: unknown): value is SourceWritebackSupported {
  return (
    record(value) &&
    value.supported === true &&
    typeof value.file === "string" &&
    /^[a-f0-9]{64}$/u.test(String(value.fileHash)) &&
    typeof value.explanation === "string" &&
    Array.isArray(value.edits) &&
    value.edits.every(
      (edit) =>
        record(edit) &&
        Number.isSafeInteger(edit.start) &&
        Number.isSafeInteger(edit.end) &&
        typeof edit.oldText === "string" &&
        typeof edit.newText === "string" &&
        typeof edit.nodeId === "string" &&
        Number.isSafeInteger(edit.operationIndex) &&
        typeof edit.description === "string",
    )
  );
}

function isSourceWritebackAnalysis(value: unknown): value is SourceWritebackAnalysis {
  return isSourceWritebackUnsupported(value) || isSourceWritebackSupported(value);
}

function isSourceWritebackPreview(value: unknown): value is SourceWritebackPreview {
  return (
    isSourceWritebackUnsupported(value) ||
    (isSourceWritebackSupported(value) &&
      "token" in value &&
      typeof value.token === "string" &&
      value.token.length >= 16 &&
      "diff" in value &&
      typeof value.diff === "string")
  );
}

function isSourceWritebackApply(value: unknown): value is SourceWritebackApply {
  if (!record(value) || value.applied === undefined) return false;
  if (value.applied === true) return /^[a-f0-9]{64}$/u.test(String(value.fileHash));
  if (value.applied !== false) return false;
  return (
    value.cancelled === true ||
    ((value.reason === "STALE_SOURCE" || value.reason === "VALIDATION_FAILED") && typeof value.explanation === "string")
  );
}

function isGeneratedTsxResponse(value: unknown): value is GeneratedTsxResponse {
  return (
    record(value) &&
    typeof value.ok === "boolean" &&
    typeof value.code === "string" &&
    Array.isArray(value.diagnostics) &&
    value.diagnostics.every(
      (diagnostic) =>
        record(diagnostic) && typeof diagnostic.code === "string" && typeof diagnostic.message === "string",
    )
  );
}

export function createStudioClient(options: StudioClientOptions = {}): StudioClient {
  const basePath = normalizeBasePath(options.basePath ?? "/api/studio");
  const fetchImplementation = options.fetch ?? globalThis.fetch;
  const timeoutMs = options.timeoutMs ?? 30_000;
  if (typeof fetchImplementation !== "function") throw new Error("Studio client needs a fetch implementation.");
  if (!Number.isFinite(timeoutMs) || timeoutMs <= 0) throw new Error("Studio timeoutMs must be positive.");

  async function request(path: string, init: RequestInit, signal: AbortSignal | undefined): Promise<Response> {
    const linked = linkedAbortSignal(signal, timeoutMs);
    try {
      return await fetchImplementation(`${basePath}${path}`, { ...init, signal: linked.signal });
    } catch (error) {
      if (linked.timedOut()) throw new StudioClientError("timeout", "The local compiler did not respond in time.");
      if (signal?.aborted) throw error;
      throw new StudioClientError("network", "Could not reach the local compiler.");
    } finally {
      linked.dispose();
    }
  }

  function headers(includeJson: boolean): Headers {
    const result = new Headers({ Accept: "application/json" });
    if (includeJson) result.set("Content-Type", "application/json");
    const token = tokenValue(options.token);
    if (token) result.set("Authorization", `Bearer ${token}`);
    return result;
  }

  return Object.freeze({
    async generatedTsx(
      document: DeckSpec,
      generatedOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<GeneratedTsxResponse> {
      const response = await request(
        "/generated-tsx",
        {
          method: "POST",
          headers: headers(true),
          cache: "no-store",
          body: JSON.stringify({ document }),
        },
        generatedOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isGeneratedTsxResponse(payload)) {
        throw new StudioClientError(
          "protocol",
          "The local compiler returned an invalid generated TSX response.",
          response.status,
        );
      }
      return payload;
    },
    async analyzeSourceWriteback(
      writebackRequest: SourceWritebackRequest,
      analyzeOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<SourceWritebackAnalysis> {
      const response = await request(
        "/source-writeback/analyze",
        {
          method: "POST",
          headers: headers(true),
          cache: "no-store",
          body: JSON.stringify(writebackRequest),
        },
        analyzeOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isSourceWritebackAnalysis(payload)) {
        throw new StudioClientError(
          "protocol",
          "The local compiler returned an invalid source capability response.",
          response.status,
        );
      }
      return payload;
    },
    async previewSourceWriteback(
      writebackRequest: SourceWritebackRequest,
      previewOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<SourceWritebackPreview> {
      const response = await request(
        "/source-writeback/preview",
        {
          method: "POST",
          headers: headers(true),
          cache: "no-store",
          body: JSON.stringify(writebackRequest),
        },
        previewOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isSourceWritebackPreview(payload)) {
        throw new StudioClientError(
          "protocol",
          "The local compiler returned an invalid source diff response.",
          response.status,
        );
      }
      return payload;
    },
    async applySourceWriteback(
      analysisToken: string,
      confirmed: boolean,
      applyOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<SourceWritebackApply> {
      const response = await request(
        "/source-writeback/apply",
        {
          method: "POST",
          headers: headers(true),
          cache: "no-store",
          body: JSON.stringify({ token: analysisToken, confirmed }),
        },
        applyOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isSourceWritebackApply(payload)) {
        throw new StudioClientError(
          "protocol",
          "The local compiler returned an invalid source apply response.",
          response.status,
        );
      }
      return payload;
    },
    async inspectTemplate(
      file: Blob,
      inspectOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<StudioTemplateInspectResponse> {
      const uploadHeaders = headers(false);
      uploadHeaders.set("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation");
      const response = await request(
        "/templates/inspect",
        {
          method: "POST",
          headers: uploadHeaders,
          cache: "no-store",
          body: file,
        },
        inspectOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isStudioTemplateInspectResponse(payload)) {
        throw new StudioClientError(
          "protocol",
          "The local compiler returned an invalid template inspection response.",
          response.status,
        );
      }
      return payload;
    },
    async exportTemplate(
      templateId: string,
      exportRequest: StudioTemplateExportRequest,
      exportOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<StudioTemplateExportResponse> {
      if (!/^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/u.test(templateId)) {
        throw new StudioClientError("protocol", "Template session identifier is invalid.");
      }
      const response = await request(
        `/templates/${templateId}/export`,
        {
          method: "POST",
          headers: headers(true),
          cache: "no-store",
          body: JSON.stringify(exportRequest),
        },
        exportOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isStudioTemplateExportResponse(payload)) {
        throw new StudioClientError(
          "protocol",
          "The local compiler returned an invalid template export response.",
          response.status,
        );
      }
      return payload;
    },
    async templateArtifact(url: string, artifactOptions: Pick<StudioCompileOptions, "signal"> = {}): Promise<Blob> {
      if (!isStudioTemplateArtifactUrl(url)) {
        throw new StudioClientError("protocol", "Template artifact URL is invalid.");
      }
      const response = await request(
        url.slice(basePath.length),
        {
          method: "GET",
          headers: headers(false),
          cache: "no-store",
        },
        artifactOptions.signal,
      );
      if (!response.ok)
        throw new StudioClientError(
          "protocol",
          "The local compiler could not serve this template artifact.",
          response.status,
        );
      return response.blob();
    },
    async importOwnedPptx(
      file: Blob,
      importOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<StudioOwnedPptxImportResponse> {
      const uploadHeaders = headers(false);
      uploadHeaders.set("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation");
      const response = await request(
        "/imports/owned-pptx",
        {
          method: "POST",
          headers: uploadHeaders,
          cache: "no-store",
          body: file,
        },
        importOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isStudioOwnedPptxImportResponse(payload)) {
        throw new StudioClientError(
          "protocol",
          "The local compiler returned an invalid PPTX import response.",
          response.status,
        );
      }
      return payload;
    },
    async artifact(
      descriptor: StudioArtifactDescriptor,
      artifactOptions: Pick<StudioCompileOptions, "signal"> = {},
    ): Promise<Blob> {
      if (!isStudioArtifactDescriptor(descriptor)) {
        throw new StudioClientError("protocol", "Studio artifact descriptor is invalid.");
      }
      const response = await request(
        descriptor.url.slice(basePath.length),
        { method: "GET", headers: headers(false), cache: "no-store" },
        artifactOptions.signal,
      );
      if (!response.ok)
        throw new StudioClientError("protocol", "The local compiler could not serve this artifact.", response.status);
      return response.blob();
    },
    async health(healthOptions: Pick<StudioCompileOptions, "signal"> = {}): Promise<boolean> {
      try {
        const response = await request(
          "/health",
          { method: "GET", headers: headers(false), cache: "no-store" },
          healthOptions.signal,
        );
        return response.ok;
      } catch (error) {
        if (healthOptions.signal?.aborted) throw error;
        return false;
      }
    },
    async compile(
      document: DeckSpec,
      target: StudioTarget,
      compileOptions: StudioCompileOptions = {},
    ): Promise<StudioCompileResponse> {
      const body: StudioCompileRequest = {
        schemaVersion: 1,
        document,
        target,
        sourceRevision: document.provenance.revision,
        ...(compileOptions.strict === undefined ? {} : { strict: compileOptions.strict }),
        ...(compileOptions.documentKey === undefined ? {} : { documentKey: compileOptions.documentKey }),
      };
      const response = await request(
        "/runs",
        {
          method: "POST",
          headers: headers(true),
          cache: "no-store",
          body: JSON.stringify(body),
        },
        compileOptions.signal,
      );
      const payload = await responseJson(response);
      if (!isStudioCompileResponse(payload)) {
        throw new StudioClientError("protocol", "The local compiler returned an invalid response.", response.status);
      }
      return payload;
    },
  });
}

declare global {
  interface Window {
    /** Injected at runtime by the local Studio launcher; never stored in the bundle or URL. */
    __PPTX_UI_STUDIO__?: Readonly<{ token?: string }>;
  }
}

export function createRuntimeStudioClient(): StudioClient | undefined {
  if (typeof window === "undefined") return undefined;
  const token = window.__PPTX_UI_STUDIO__?.token;
  if (!token) return undefined;
  return createStudioClient({ token });
}
