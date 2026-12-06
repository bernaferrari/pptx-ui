import { TsxWritebackService, type TsxWritebackServiceOptions } from "@pptx-ui/mcp/tsx-writeback";
import { createReadStream } from "node:fs";
import { createServer, type IncomingMessage, type Server, type ServerResponse } from "node:http";
import { lstat, mkdtemp, rm } from "node:fs/promises";
import { randomBytes, timingSafeEqual } from "node:crypto";
import type { Socket } from "node:net";
import { tmpdir } from "node:os";
import { isAbsolute, relative, resolve } from "node:path";
import { pipeline } from "node:stream/promises";
import { Worker } from "node:worker_threads";
import {
  composeDocumentForTarget,
  metricGridPattern,
  metricGridSourceEditAdapter,
  patternRole,
} from "@pptx-ui/components";
import {
  generatePrimitiveTsx,
  isDeckSpec,
  isSourceMapSpec,
  type DeckPatch,
  type DeckSpec,
  type Diagnostic,
  type SourceMapSpec,
} from "@pptx-ui/core";
import {
  isStudioTemplateExportRequest,
  parseStudioCompileRequest,
  type StudioArtifactDescriptor,
  type StudioArtifactKind,
  type StudioCompileFailure,
  type StudioCompileRequest,
  type StudioCompileResponse,
  type StudioCompileSuccess,
  type StudioOwnedPptxImportResponse,
  type StudioTemplateExportResponse,
  type StudioTemplateInspectResponse,
  type TemplateSpec,
} from "@pptx-ui/core/studio";
import {
  readOwnedPptx,
  exportTemplateCopy,
  inspectForeignPptxTemplate,
  type PresentationRunArtifact,
} from "pptx-ui/studio";
import type { StudioRenderWorkerMessage, StudioRenderWorkerResult } from "./studio-render-worker.js";

const MEBIBYTE = 1024 * 1024;
const TARGET_COMPOSER_VERSION = 1 as const;
const defaultLimits = Object.freeze({
  maxBodyBytes: 5 * MEBIBYTE,
  maxImportBytes: 64 * MEBIBYTE,
  maxNodes: 10_000,
  maxSlides: 100,
  maxEmbeddedAssetBytes: 25 * MEBIBYTE,
  maxStringLength: MEBIBYTE,
  requestTimeoutMs: 30_000,
  maxPendingJobs: 32,
  maxQueueWaitMs: 30_000,
  maxCompletedRuns: 10,
  maxTemplateSessions: 5,
  runTtlMs: 15 * 60_000,
  closeTimeoutMs: 5_000,
});

const artifactFiles: Readonly<
  Record<StudioArtifactKind, { readonly filename: string; readonly disposition: "inline" | "attachment" }>
> = Object.freeze({
  pptx: { filename: "deck.pptx", disposition: "attachment" },
  html: { filename: "preview.html", disposition: "inline" },
  manifest: { filename: "deck.manifest.json", disposition: "inline" },
  diagnostics: { filename: "diagnostics.json", disposition: "inline" },
  layout: { filename: "layout.json", disposition: "inline" },
  deckspec: { filename: "document.pptx-ui.json", disposition: "attachment" },
});

const validRunId = /^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/u;

export interface StudioServerLimits {
  readonly maxBodyBytes?: number;
  readonly maxImportBytes?: number;
  readonly maxNodes?: number;
  readonly maxSlides?: number;
  readonly maxEmbeddedAssetBytes?: number;
  readonly maxStringLength?: number;
  readonly requestTimeoutMs?: number;
  readonly maxPendingJobs?: number;
  readonly maxQueueWaitMs?: number;
  readonly maxCompletedRuns?: number;
  readonly maxTemplateSessions?: number;
  readonly runTtlMs?: number;
  readonly closeTimeoutMs?: number;
}

export interface StartStudioServerOptions {
  /** The server only binds loopback hosts. Defaults to 127.0.0.1. */
  readonly host?: "127.0.0.1" | "::1";
  /** Defaults to an OS-selected ephemeral port. */
  readonly port?: number;
  /** Exact browser origins allowed to use the authenticated API. */
  readonly allowedOrigins?: readonly string[];
  readonly limits?: StudioServerLimits;
  /** Explicitly enables local source mutation inside one trusted absolute root. */
  readonly sourceWriteback?: {
    readonly projectRoot: string;
    readonly validate?: TsxWritebackServiceOptions["validate"];
  };
}

export interface StudioServerHandle {
  readonly url: string;
  readonly host: string;
  readonly port: number;
  /** Send as `Authorization: Bearer <token>`; never put it in a URL. */
  readonly token: string;
  /** Node-caller-only diagnostic handle for lifecycle tests; never sent by HTTP. */
  readonly sessionDirectory: string;
  close(): Promise<void>;
}

type StudioRunStatus = "running" | "complete" | "stale" | "failed";

interface StudioRun {
  readonly id: string;
  readonly documentId: string;
  readonly directory: string;
  readonly sourceRevision: string;
  readonly compiledRevision: string;
  readonly target: StudioCompileRequest["target"];
  readonly artifacts: readonly PresentationRunArtifact[];
  readonly diagnostics: readonly Diagnostic[];
  readonly stats: StudioCompileSuccess["stats"];
  readonly createdAt: number;
  completedAt?: number;
  status: StudioRunStatus;
}

interface StudioJob {
  readonly request: StudioCompileRequest;
  readonly documentId: string;
  readonly sequence: number;
  readonly enqueuedAt: number;
  stale: boolean;
  settled: boolean;
  queueTimer: ReturnType<typeof setTimeout> | undefined;
  readonly resolves: Array<(response: StudioCompileResponse) => void>;
}

interface StudioRenderExecution {
  readonly ready: Promise<void>;
  readonly result: Promise<StudioRenderWorkerResult>;
  terminate(): Promise<void>;
}

interface StudioServerTestHooks {
  /** Private compiled-module seam. It is not re-exported from @pptx-ui/cli. */
  readonly hangFirstRender?: Readonly<{ timeoutMs: number }>;
  readonly beforeRender?: (documentId: string) => Promise<void>;
  readonly onWorkerReady?: () => void;
  readonly onPendingJobCount?: (count: number) => void;
}

interface StudioTemplateSession {
  readonly id: string;
  readonly sourceBytes: Uint8Array;
  readonly spec: TemplateSpec;
  readonly previewSvg: string;
  readonly adapter: Readonly<{ package: "@office-kit/pptx"; version: string }>;
  readonly createdAt: number;
  outputBytes?: Uint8Array;
  exportResponse?: StudioTemplateExportResponse;
}

class StudioRequestError extends Error {
  constructor(
    readonly status: number,
    readonly code: StudioCompileFailure["code"],
    message: string,
  ) {
    super(message);
    this.name = "StudioRequestError";
  }
}

function normalizedLimits(input: StudioServerLimits | undefined): Required<StudioServerLimits> {
  const output = { ...defaultLimits, ...input };
  for (const [key, value] of Object.entries(output)) {
    if (!Number.isSafeInteger(value) || value <= 0)
      throw new Error(`Studio server limit ${key} must be a positive integer.`);
  }
  return output;
}

function isLoopbackHost(host: string): host is "127.0.0.1" | "::1" {
  return host === "127.0.0.1" || host === "::1";
}

function failure(
  code: StudioCompileFailure["code"],
  message: string,
  sourceRevision?: string,
  diagnostics?: readonly Diagnostic[],
): StudioCompileFailure {
  return {
    ok: false,
    code,
    message,
    ...(sourceRevision === undefined ? {} : { sourceRevision }),
    ...(diagnostics === undefined ? {} : { diagnostics: sanitizeDiagnostics(diagnostics) }),
  };
}

function sanitizeDiagnostics(items: readonly Diagnostic[]): readonly Diagnostic[] {
  return items.map((item) => ({
    code: item.code.slice(0, 120),
    severity: item.severity,
    message: item.message.slice(0, 500),
    ...(item.slideId === undefined ? {} : { slideId: item.slideId.slice(0, 128) }),
    ...(item.nodeId === undefined ? {} : { nodeId: item.nodeId.slice(0, 128) }),
    ...(item.element === undefined ? {} : { element: item.element.slice(0, 80) }),
    ...(item.suggestion === undefined ? {} : { suggestion: item.suggestion.slice(0, 500) }),
  }));
}

function isDirectChild(parent: string, candidate: string): boolean {
  const pathFromParent = relative(parent, candidate);
  return (
    pathFromParent.length > 0 &&
    pathFromParent !== ".." &&
    !pathFromParent.startsWith("../") &&
    !pathFromParent.startsWith("..\\") &&
    !isAbsolute(pathFromParent) &&
    !pathFromParent.includes("/") &&
    !pathFromParent.includes("\\")
  );
}

function runDirectory(sessionDirectory: string, runId: string): string {
  if (!validRunId.test(runId)) throw new Error("Invalid internal Studio run id.");
  const directory = resolve(sessionDirectory, runId);
  if (!isDirectChild(sessionDirectory, directory)) throw new Error("Studio run directory escaped its session root.");
  return directory;
}

function requestOrigin(request: IncomingMessage): string | undefined {
  const origin = request.headers.origin;
  return typeof origin === "string" && origin.length > 0 ? origin : undefined;
}

function validToken(request: IncomingMessage, token: string): boolean {
  const authorization = request.headers.authorization;
  if (typeof authorization !== "string" || !authorization.startsWith("Bearer ")) return false;
  const supplied = Buffer.from(authorization.slice("Bearer ".length));
  const expected = Buffer.from(token);
  return supplied.length === expected.length && timingSafeEqual(supplied, expected);
}

function responseHeaders(origin?: string): Record<string, string> {
  return {
    "cache-control": "no-store, max-age=0",
    "x-content-type-options": "nosniff",
    "referrer-policy": "no-referrer",
    "content-security-policy":
      "default-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:; script-src 'none'; object-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'",
    ...(origin === undefined
      ? {}
      : {
          "access-control-allow-origin": origin,
          "access-control-allow-headers": "authorization, content-type",
          "access-control-allow-methods": "GET, HEAD, POST, DELETE, OPTIONS",
          vary: "Origin",
        }),
  };
}

function sendJson(response: ServerResponse, status: number, payload: unknown, origin?: string): void {
  const body = `${JSON.stringify(payload)}\n`;
  response.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    "content-length": String(Buffer.byteLength(body)),
    ...responseHeaders(origin),
  });
  response.end(body);
}

function authorize(
  request: IncomingMessage,
  response: ServerResponse,
  token: string,
  allowedOrigins: ReadonlySet<string>,
): string | undefined {
  // Browsers omit Origin on same-origin GETs. Match the browser's fetch
  // metadata and the original Host, which the Vite proxy preserves.
  const sameOriginGet = request.method === "GET" && request.headers["sec-fetch-site"] === "same-origin";
  const origin =
    requestOrigin(request) ??
    (sameOriginGet ? [...allowedOrigins].find((allowed) => new URL(allowed).host === request.headers.host) : undefined);
  if (origin === undefined || !allowedOrigins.has(origin)) {
    sendJson(response, 403, failure("UNAUTHORIZED", "Studio request origin is not allowed."));
    return undefined;
  }
  if (!validToken(request, token)) {
    sendJson(response, 401, failure("UNAUTHORIZED", "Studio authorization token is invalid."), origin);
    return undefined;
  }
  return origin;
}

function readJsonBody(request: IncomingMessage, limits: Required<StudioServerLimits>): Promise<unknown> {
  const contentType = request.headers["content-type"];
  if (typeof contentType !== "string" || !/^application\/json(?:\s*;|$)/iu.test(contentType)) {
    throw new StudioRequestError(415, "INVALID_REQUEST", "Studio compile requests require application/json.");
  }
  const contentLength = request.headers["content-length"];
  if (typeof contentLength === "string" && Number.parseInt(contentLength, 10) > limits.maxBodyBytes) {
    request.resume();
    throw new StudioRequestError(413, "LIMIT_EXCEEDED", "Studio compile request exceeds the body size limit.");
  }
  return new Promise((resolveBody, rejectBody) => {
    const chunks: Buffer[] = [];
    let bytes = 0;
    let settled = false;
    const settle = (callback: () => void): void => {
      if (settled) return;
      settled = true;
      clearTimeout(timeout);
      callback();
    };
    const timeout = setTimeout(() => {
      request.resume();
      settle(() => rejectBody(new StudioRequestError(408, "LIMIT_EXCEEDED", "Studio compile request timed out.")));
    }, limits.requestTimeoutMs);
    request.on("data", (chunk: Buffer) => {
      if (settled) return;
      bytes += chunk.length;
      if (bytes > limits.maxBodyBytes) {
        request.resume();
        settle(() =>
          rejectBody(
            new StudioRequestError(413, "LIMIT_EXCEEDED", "Studio compile request exceeds the body size limit."),
          ),
        );
        return;
      }
      chunks.push(chunk);
    });
    request.once("error", () =>
      settle(() =>
        rejectBody(new StudioRequestError(400, "INVALID_REQUEST", "Studio compile request could not be read.")),
      ),
    );
    request.once("end", () =>
      settle(() => {
        try {
          resolveBody(JSON.parse(Buffer.concat(chunks).toString("utf8")));
        } catch {
          rejectBody(new StudioRequestError(400, "INVALID_REQUEST", "Studio compile request contains invalid JSON."));
        }
      }),
    );
  });
}

function readPptxBody(request: IncomingMessage, limits: Required<StudioServerLimits>): Promise<Uint8Array> {
  const contentType = request.headers["content-type"];
  if (
    typeof contentType !== "string" ||
    !/^(?:application\/vnd\.openxmlformats-officedocument\.presentationml\.presentation|application\/octet-stream)(?:\s*;|$)/iu.test(
      contentType,
    )
  ) {
    throw new StudioRequestError(415, "INVALID_REQUEST", "PPTX upload requires PowerPoint or octet-stream bytes.");
  }
  const contentLength = request.headers["content-length"];
  if (typeof contentLength === "string" && Number.parseInt(contentLength, 10) > limits.maxImportBytes) {
    request.resume();
    throw new StudioRequestError(413, "LIMIT_EXCEEDED", "PPTX upload exceeds the size limit.");
  }
  return new Promise((resolveBody, rejectBody) => {
    const chunks: Buffer[] = [];
    let bytes = 0;
    let settled = false;
    const settle = (callback: () => void): void => {
      if (settled) return;
      settled = true;
      clearTimeout(timeout);
      callback();
    };
    const timeout = setTimeout(() => {
      request.resume();
      settle(() => rejectBody(new StudioRequestError(408, "LIMIT_EXCEEDED", "PPTX upload timed out.")));
    }, limits.requestTimeoutMs);
    request.on("data", (chunk: Buffer) => {
      if (settled) return;
      bytes += chunk.length;
      if (bytes > limits.maxImportBytes) {
        request.resume();
        settle(() => rejectBody(new StudioRequestError(413, "LIMIT_EXCEEDED", "PPTX upload exceeds the size limit.")));
        return;
      }
      chunks.push(chunk);
    });
    request.once("error", () =>
      settle(() => rejectBody(new StudioRequestError(400, "INVALID_REQUEST", "PPTX upload bytes could not be read."))),
    );
    request.once("end", () => settle(() => resolveBody(Buffer.concat(chunks))));
  });
}

function importResponse(result: Awaited<ReturnType<typeof readOwnedPptx>>): StudioOwnedPptxImportResponse {
  if (result.status === "no-source") {
    return {
      ok: false,
      tier: "no-source",
      code: "NO_PPTX_UI_SOURCE",
      message:
        "This PPTX has no PPTX UI source. Foreign PPTX import is unsupported; use the template bridge when available.",
    };
  }
  if (result.status === "invalid") {
    return {
      ok: false,
      tier: "invalid",
      code: result.code,
      message:
        "Embedded PPTX UI source is invalid or has been altered. Import was refused; the original file is unchanged.",
    };
  }
  return {
    ok: true,
    tier: "owned-pptx",
    message: "PPTX UI-owned PPTX — lossless source round trip",
    document: result.document,
    target: result.metadata.target,
    revision: result.metadata.revision,
    generator: result.metadata.generator,
    slideCount: Object.values(result.document.structure.nodes).filter((node) => node.type === "slide").length,
  };
}

function encodedDataSize(source: string): number {
  if (!source.startsWith("data:")) {
    throw new StudioRequestError(400, "INVALID_REQUEST", "Studio accepts embedded data assets only.");
  }
  const comma = source.indexOf(",");
  if (comma < 0) throw new StudioRequestError(400, "INVALID_REQUEST", "Studio data asset is malformed.");
  const metadata = source.slice(0, comma).toLowerCase();
  const payload = source.slice(comma + 1);
  if (metadata.includes(";base64")) {
    if (!/^[a-z0-9+/]*={0,2}$/iu.test(payload) || payload.length % 4 === 1) {
      throw new StudioRequestError(400, "INVALID_REQUEST", "Studio data asset is not valid base64.");
    }
    return Math.floor((payload.length * 3) / 4) - (payload.endsWith("==") ? 2 : payload.endsWith("=") ? 1 : 0);
  }
  try {
    return Buffer.byteLength(decodeURIComponent(payload), "utf8");
  } catch {
    throw new StudioRequestError(400, "INVALID_REQUEST", "Studio data asset encoding is invalid.");
  }
}

function validateStringLimits(value: unknown, limits: Required<StudioServerLimits>, seen = new Set<object>()): void {
  if (typeof value === "string") {
    if (value.length > limits.maxStringLength)
      throw new StudioRequestError(413, "LIMIT_EXCEEDED", "Studio compile request contains an oversized string.");
    return;
  }
  if (value === null || typeof value !== "object" || seen.has(value)) return;
  seen.add(value);
  if (Array.isArray(value)) value.forEach((item) => validateStringLimits(item, limits, seen));
  else Object.values(value).forEach((item) => validateStringLimits(item, limits, seen));
  seen.delete(value);
}

function validateRequestLimits(request: StudioCompileRequest, limits: Required<StudioServerLimits>): void {
  const nodes = Object.values(request.document.structure.nodes);
  if (nodes.length > limits.maxNodes)
    throw new StudioRequestError(413, "LIMIT_EXCEEDED", "Studio document exceeds the node limit.");
  if (nodes.filter((node) => node.type === "slide").length > limits.maxSlides) {
    throw new StudioRequestError(413, "LIMIT_EXCEEDED", "Studio document exceeds the slide limit.");
  }
  validateStringLimits(request, limits);
  let embeddedAssetBytes = 0;
  for (const asset of Object.values(request.document.assets)) {
    embeddedAssetBytes += encodedDataSize(asset.src);
    if (embeddedAssetBytes > limits.maxEmbeddedAssetBytes) {
      throw new StudioRequestError(413, "LIMIT_EXCEEDED", "Studio document exceeds the embedded asset limit.");
    }
  }
}

function parseRequest(value: unknown, limits: Required<StudioServerLimits>): StudioCompileRequest {
  try {
    const request = parseStudioCompileRequest(value);
    validateRequestLimits(request, limits);
    return request;
  } catch (error) {
    if (error instanceof StudioRequestError) throw error;
    const message = error instanceof Error ? error.message : "Studio compile request is invalid.";
    const revisionMismatch = message.includes("sourceRevision does not match");
    throw new StudioRequestError(
      400,
      revisionMismatch ? "REVISION_MISMATCH" : "INVALID_REQUEST",
      revisionMismatch
        ? "Studio compile request revision does not match its document."
        : "Studio compile request is invalid.",
    );
  }
}

interface StudioSourceWritebackRequest {
  readonly document: DeckSpec;
  readonly sourceMap: SourceMapSpec;
  readonly patch: DeckPatch;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function isWritebackOperation(value: unknown): boolean {
  if (!isRecord(value) || typeof value.type !== "string") return false;
  if (value.type === "set-text") return typeof value.targetId === "string" && typeof value.text === "string";
  if (value.type === "set-props") {
    return (
      typeof value.targetId === "string" &&
      (value.props === undefined || isRecord(value.props)) &&
      (value.unset === undefined ||
        (Array.isArray(value.unset) && value.unset.every((item) => typeof item === "string")))
    );
  }
  if (value.type === "remove-node") return typeof value.targetId === "string";
  if (value.type === "replace-node") return typeof value.targetId === "string" && isRecord(value.node);
  if (value.type === "insert-child") {
    return (
      typeof value.parentId === "string" &&
      isRecord(value.node) &&
      (value.index === undefined || (Number.isSafeInteger(value.index) && (value.index as number) >= 0))
    );
  }
  return false;
}

function parseSourceWritebackRequest(
  value: unknown,
  limits: Required<StudioServerLimits>,
): StudioSourceWritebackRequest {
  validateStringLimits(value, limits);
  if (
    !isRecord(value) ||
    Object.keys(value).some((key) => key !== "document" && key !== "sourceMap" && key !== "patch") ||
    !isDeckSpec(value.document) ||
    !isSourceMapSpec(value.sourceMap) ||
    !isRecord(value.patch) ||
    value.patch.schemaVersion !== 1 ||
    typeof value.patch.id !== "string" ||
    (value.patch.baseRevision !== undefined && typeof value.patch.baseRevision !== "string") ||
    !Array.isArray(value.patch.operations) ||
    value.patch.operations.length === 0 ||
    !value.patch.operations.every(isWritebackOperation)
  ) {
    throw new StudioRequestError(400, "INVALID_REQUEST", "Studio source write-back request is invalid.");
  }
  return { document: value.document, sourceMap: value.sourceMap, patch: value.patch as unknown as DeckPatch };
}

function mappedWritebackFile(request: StudioSourceWritebackRequest): string | undefined {
  const files = new Set<string>();
  for (const operation of request.patch.operations) {
    const targetId = operation.type === "insert-child" ? operation.parentId : operation.targetId;
    if (typeof targetId !== "string" || targetId.length === 0) {
      throw new StudioRequestError(400, "INVALID_REQUEST", "Source write-back operation target is invalid.");
    }
    const entry = request.sourceMap.sources[targetId];
    const location = entry?.invocation ?? entry?.authored;
    if (!location) return undefined;
    files.add(location.file);
  }
  if (files.size !== 1)
    throw new StudioRequestError(422, "INVALID_REQUEST", "Source write-back operations must map to one file.");
  return [...files][0]!;
}

function parseApplyRequest(value: unknown): { readonly token: string; readonly confirmed: boolean } {
  if (
    !isRecord(value) ||
    Object.keys(value).some((key) => key !== "token" && key !== "confirmed") ||
    typeof value.token !== "string" ||
    value.token.length < 16 ||
    typeof value.confirmed !== "boolean"
  ) {
    throw new StudioRequestError(400, "INVALID_REQUEST", "Studio source apply request is invalid.");
  }
  return { token: value.token, confirmed: value.confirmed };
}

function successfulRun(run: StudioRun): StudioCompileSuccess {
  const artifacts: readonly StudioArtifactDescriptor[] = run.artifacts.map((artifact) => ({
    kind: artifact.kind,
    url: `/api/studio/runs/${run.id}/artifacts/${artifact.kind}`,
    mediaType: artifact.mediaType,
    bytes: artifact.bytes,
  }));
  return {
    ok: true,
    runId: run.id,
    sourceRevision: run.sourceRevision,
    compiledRevision: run.compiledRevision,
    target: run.target,
    artifacts,
    diagnostics: sanitizeDiagnostics(run.diagnostics),
    stats: run.stats,
  };
}

function startRenderWorker(
  input: Readonly<{
    compiledDocument: DeckSpec;
    sourceDocument: DeckSpec;
    outputDirectory: string;
    target: StudioCompileRequest["target"];
    targetComposerVersion: number;
    patterns: readonly Readonly<{ id: string; version: number }>[];
    strict: boolean;
    testMode?: "hang-before-render";
  }>,
): StudioRenderExecution {
  const worker = new Worker(new URL("./studio-render-worker.js", import.meta.url), {
    workerData: input,
    // The render entry is a real module file; inheriting flags such as
    // --input-type from an embedding process makes Node reject that file.
    execArgv: [],
  });
  let completed = false;
  let ready = false;
  let termination: Promise<void> | undefined;
  let resolveReady!: () => void;
  let rejectReady!: (error: Error) => void;
  const readyPromise = new Promise<void>((resolveWorkerReady, rejectWorkerReady) => {
    resolveReady = resolveWorkerReady;
    rejectReady = rejectWorkerReady;
  });
  const result = new Promise<StudioRenderWorkerResult>((resolveResult, rejectResult) => {
    const fail = (): void => {
      if (completed) return;
      completed = true;
      const error = new Error("Studio render worker failed.");
      if (!ready) rejectReady(error);
      rejectResult(error);
    };
    worker.on("message", (message: StudioRenderWorkerMessage) => {
      if (message.type === "ready") {
        if (!ready) {
          ready = true;
          resolveReady();
        }
        return;
      }
      if (completed) return;
      completed = true;
      if (message.ok) resolveResult(message.result);
      else rejectResult(new Error("Studio render worker failed."));
    });
    worker.once("error", fail);
    worker.once("exit", (code) => {
      if (!completed || code !== 0) fail();
    });
  });
  return {
    ready: readyPromise,
    result,
    terminate(): Promise<void> {
      termination ??= worker.terminate().then(() => undefined);
      return termination;
    },
  };
}

/**
 * Starts the authenticated loopback bridge between browser-safe DeckSpec input
 * and the trusted Node compiler. POST /runs is synchronous: it returns 201
 * only after a complete artifact run has been published.
 */
async function startStudioServerInternal(
  options: StartStudioServerOptions = {},
  testHooks?: StudioServerTestHooks,
): Promise<StudioServerHandle> {
  const host = options.host ?? "127.0.0.1";
  if (!isLoopbackHost(host)) throw new Error("Studio server may bind only to 127.0.0.1 or ::1.");
  const port = options.port ?? 0;
  if (!Number.isSafeInteger(port) || port < 0 || port > 65_535) throw new Error("Studio server port is invalid.");
  const limits = normalizedLimits(options.limits);
  if (
    testHooks?.hangFirstRender !== undefined &&
    (!Number.isSafeInteger(testHooks.hangFirstRender.timeoutMs) || testHooks.hangFirstRender.timeoutMs <= 0)
  ) {
    throw new Error("Studio test render timeout must be a positive integer.");
  }
  const token = randomBytes(32).toString("base64url");
  const sourceWriteback =
    options.sourceWriteback === undefined
      ? undefined
      : new TsxWritebackService({
          projectRoot: options.sourceWriteback.projectRoot,
          ...(options.sourceWriteback.validate === undefined ? {} : { validate: options.sourceWriteback.validate }),
        });
  const sessionDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-studio-"));
  const allowedOrigins = new Set(options.allowedOrigins ?? []);
  const runs = new Map<string, StudioRun>();
  const templates = new Map<string, StudioTemplateSession>();
  const currentRunByDocument = new Map<string, string>();
  const latestSequenceByDocument = new Map<string, number>();
  let sequence = 0;
  let active: StudioJob | undefined;
  const pending: StudioJob[] = [];
  let activePromise: Promise<void> | undefined;
  let activeRender: StudioRenderExecution | undefined;
  let hangFirstRender = testHooks?.hangFirstRender;
  let closed = false;
  let closePromise: Promise<void> | undefined;

  const removeRun = async (run: StudioRun): Promise<void> => {
    if (!isDirectChild(sessionDirectory, run.directory))
      throw new Error("Studio cleanup refused a directory outside its session root.");
    await rm(run.directory, { recursive: true, force: true });
    runs.delete(run.id);
    if (currentRunByDocument.get(run.documentId) === run.id) currentRunByDocument.delete(run.documentId);
  };

  const evictCompletedRuns = async (): Promise<void> => {
    const now = Date.now();
    const complete = [...runs.values()]
      .filter((run) => run.status !== "running")
      .sort((left, right) => (left.completedAt ?? left.createdAt) - (right.completedAt ?? right.createdAt));
    const expired = complete.filter((run) => now - (run.completedAt ?? run.createdAt) >= limits.runTtlMs);
    for (const run of expired) await removeRun(run);
    const remaining = [...runs.values()]
      .filter((run) => run.status !== "running")
      .sort((left, right) => (left.completedAt ?? left.createdAt) - (right.completedAt ?? right.createdAt));
    while (remaining.length > limits.maxCompletedRuns) {
      const run = remaining.shift();
      if (run) await removeRun(run);
    }
  };

  const evictTemplates = (): void => {
    const now = Date.now();
    for (const [id, session] of templates) {
      if (now - session.createdAt >= limits.runTtlMs) templates.delete(id);
    }
    while (templates.size > limits.maxTemplateSessions) {
      const oldest = templates.keys().next().value as string | undefined;
      if (oldest === undefined) break;
      templates.delete(oldest);
    }
  };

  const settle = (job: StudioJob, response: StudioCompileResponse): void => {
    if (job.settled) return;
    job.settled = true;
    if (job.queueTimer !== undefined) {
      clearTimeout(job.queueTimer);
      job.queueTimer = undefined;
    }
    for (const resolveJob of job.resolves.splice(0)) resolveJob(response);
  };

  const removeRunDirectory = async (directory: string): Promise<void> => {
    if (!isDirectChild(sessionDirectory, directory))
      throw new Error("Studio cleanup refused a directory outside its session root.");
    await rm(directory, { recursive: true, force: true });
  };

  const execute = async (job: StudioJob): Promise<void> => {
    let composition: ReturnType<typeof composeDocumentForTarget>;
    try {
      composition = composeDocumentForTarget(job.request.document, job.request.target);
    } catch {
      settle(job, failure("COMPILE_FAILED", "Studio target composition failed.", job.request.sourceRevision));
      return;
    }
    if (composition.diagnostics.some((diagnostic) => diagnostic.severity === "error")) {
      settle(
        job,
        failure(
          "COMPILE_FAILED",
          "Studio target composition could not produce a valid document.",
          job.request.sourceRevision,
          composition.diagnostics,
        ),
      );
      return;
    }
    const id = `r-${randomBytes(18).toString("base64url")}`;
    const directory = runDirectory(sessionDirectory, id);
    let run: StudioRun | undefined;
    let timeout: ReturnType<typeof setTimeout> | undefined;
    try {
      if (testHooks?.beforeRender) await testHooks.beforeRender(job.documentId);
      const renderTest = hangFirstRender;
      hangFirstRender = undefined;
      const render = startRenderWorker({
        compiledDocument: composition.compiledDocument,
        sourceDocument: job.request.document,
        outputDirectory: directory,
        target: job.request.target,
        targetComposerVersion: TARGET_COMPOSER_VERSION,
        patterns: Object.values(job.request.document.structure.nodes).some(
          (node) => node.props.role === patternRole(metricGridPattern),
        )
          ? [{ id: metricGridPattern.id, version: metricGridPattern.version }]
          : [],
        strict: job.request.strict ?? true,
        ...(renderTest === undefined ? {} : { testMode: "hang-before-render" as const }),
      });
      activeRender = render;
      if (renderTest === undefined) {
        void render.ready.catch(() => undefined);
      } else {
        await render.ready;
        testHooks?.onWorkerReady?.();
      }
      const timeoutResult = Symbol("studio-render-timeout");
      const outcome = await Promise.race([
        render.result.then(
          (rendered) => ({ rendered }) as const,
          () => ({ failed: true }) as const,
        ),
        new Promise<typeof timeoutResult>((resolveTimeout) => {
          timeout = setTimeout(() => resolveTimeout(timeoutResult), renderTest?.timeoutMs ?? limits.requestTimeoutMs);
        }),
      ]);
      if (outcome === timeoutResult) {
        await render.terminate();
        await removeRunDirectory(directory);
        settle(
          job,
          failure("LIMIT_EXCEEDED", "Studio compilation exceeded the request time limit.", job.request.sourceRevision),
        );
        return;
      }
      if ("failed" in outcome) {
        if (job.stale) {
          await removeRunDirectory(directory);
          settle(
            job,
            failure(
              "REVISION_MISMATCH",
              "Studio compilation was superseded by a newer revision.",
              job.request.sourceRevision,
            ),
          );
          return;
        }
        throw new Error("Studio render worker failed.");
      }
      const rendered = outcome.rendered;
      if (closed) {
        await render.terminate();
        await removeRunDirectory(directory);
        return;
      }
      const expectedPaths = new Set(
        Object.entries(artifactFiles).map(([kind, item]) => `${kind}:${resolve(directory, item.filename)}`),
      );
      if (rendered.artifacts.some((artifact) => !expectedPaths.has(`${artifact.kind}:${artifact.path}`))) {
        throw new Error("Studio artifact facade returned an unexpected artifact path.");
      }
      if (job.stale || latestSequenceByDocument.get(job.documentId) !== job.sequence) {
        await removeRunDirectory(directory);
        settle(
          job,
          failure(
            "REVISION_MISMATCH",
            "Studio compilation was superseded by a newer revision.",
            job.request.sourceRevision,
          ),
        );
        return;
      }
      run = {
        id,
        documentId: job.documentId,
        directory,
        sourceRevision: composition.sourceRevision,
        compiledRevision: rendered.compiledRevision,
        target: job.request.target,
        artifacts: rendered.artifacts,
        diagnostics: [...composition.diagnostics, ...rendered.diagnostics],
        stats: rendered.stats,
        createdAt: Date.now(),
        completedAt: Date.now(),
        status: "complete",
      };
      runs.set(run.id, run);
      currentRunByDocument.set(job.documentId, run.id);
      settle(job, successfulRun(run));
      await evictCompletedRuns();
    } catch {
      if (!job.settled && !closed) {
        settle(job, failure("COMPILE_FAILED", "Studio compilation failed.", job.request.sourceRevision));
      }
      if (run) await removeRun(run);
      else await removeRunDirectory(directory);
    } finally {
      if (timeout !== undefined) clearTimeout(timeout);
      activeRender = undefined;
    }
  };

  const pump = (): void => {
    if (closed || active || pending.length === 0) return;
    while (pending.length > 0) {
      const candidate = pending.shift();
      if (!candidate) continue;
      testHooks?.onPendingJobCount?.(pending.length);
      if (candidate.queueTimer !== undefined) {
        clearTimeout(candidate.queueTimer);
        candidate.queueTimer = undefined;
      }
      if (Date.now() - candidate.enqueuedAt >= limits.maxQueueWaitMs) {
        settle(
          candidate,
          failure(
            "LIMIT_EXCEEDED",
            "Studio compilation exceeded the queue wait limit.",
            candidate.request.sourceRevision,
          ),
        );
        continue;
      }
      active = candidate;
      break;
    }
    if (!active) return;
    const running = active;
    activePromise = execute(running).finally(() => {
      if (active === running) active = undefined;
      activePromise = undefined;
      pump();
    });
  };

  const enqueue = (request: StudioCompileRequest): Promise<StudioCompileResponse> =>
    new Promise((resolveJob) => {
      if (closed) {
        resolveJob(failure("LIMIT_EXCEEDED", "Studio server is closing.", request.sourceRevision));
        return;
      }
      const documentId = request.documentKey ?? request.document.structure.rootId;
      const isIdentical = (job: StudioJob): boolean =>
        !job.stale &&
        job.documentId === documentId &&
        job.request.sourceRevision === request.sourceRevision &&
        job.request.target === request.target &&
        (job.request.strict ?? true) === (request.strict ?? true);
      if (active && isIdentical(active)) {
        active.resolves.push(resolveJob);
        return;
      }
      const identicalPending = pending.find(isIdentical);
      if (identicalPending) {
        identicalPending.resolves.push(resolveJob);
        return;
      }
      const existingIndex = pending.findIndex((item) => item.documentId === documentId);
      if (existingIndex < 0 && pending.length >= limits.maxPendingJobs) {
        resolveJob(failure("LIMIT_EXCEEDED", "Studio compilation queue is full.", request.sourceRevision));
        return;
      }
      const job: StudioJob = {
        request,
        documentId,
        sequence: ++sequence,
        enqueuedAt: Date.now(),
        stale: false,
        settled: false,
        queueTimer: undefined,
        resolves: [resolveJob],
      };
      latestSequenceByDocument.set(documentId, job.sequence);
      if (active && active.documentId === documentId) {
        active.stale = true;
        void activeRender?.terminate().catch(() => undefined);
      }
      if (existingIndex >= 0) {
        const existing = pending[existingIndex];
        if (existing)
          settle(
            existing,
            failure(
              "REVISION_MISMATCH",
              "Studio compilation was superseded before it started.",
              existing.request.sourceRevision,
            ),
          );
        pending.splice(existingIndex, 1, job);
      } else {
        pending.push(job);
      }
      testHooks?.onPendingJobCount?.(pending.length);
      job.queueTimer = setTimeout(() => {
        const index = pending.indexOf(job);
        if (index < 0) return;
        pending.splice(index, 1);
        testHooks?.onPendingJobCount?.(pending.length);
        settle(
          job,
          failure("LIMIT_EXCEEDED", "Studio compilation exceeded the queue wait limit.", job.request.sourceRevision),
        );
        pump();
      }, limits.maxQueueWaitMs);
      job.queueTimer.unref();
      pump();
    });

  const server: Server = createServer(async (request, response) => {
    try {
      const pathname = new URL(request.url ?? "/", "http://studio.local").pathname;
      if (pathname.includes("..") || /%2f|%5c/iu.test(pathname)) {
        sendJson(response, 404, failure("INVALID_REQUEST", "Studio route was not found."));
        return;
      }
      if (request.method === "OPTIONS") {
        const origin = requestOrigin(request);
        if (origin === undefined || !allowedOrigins.has(origin)) {
          sendJson(response, 403, failure("UNAUTHORIZED", "Studio request origin is not allowed."));
          return;
        }
        response.writeHead(204, responseHeaders(origin));
        response.end();
        return;
      }
      if (pathname === "/api/studio/health") {
        if (request.method !== "GET" && request.method !== "HEAD") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Studio route does not support this method."));
          return;
        }
        sendJson(response, 200, { status: closed ? "closing" : "ok" });
        return;
      }
      const origin = authorize(request, response, token, allowedOrigins);
      if (origin === undefined) return;
      await evictCompletedRuns();
      evictTemplates();
      if (pathname === "/api/studio/generated-tsx") {
        if (request.method !== "POST") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Generated TSX requires POST."), origin);
          return;
        }
        const body = await readJsonBody(request, limits);
        if (!isRecord(body) || Object.keys(body).some((key) => key !== "document") || !isDeckSpec(body.document)) {
          throw new StudioRequestError(400, "INVALID_REQUEST", "Generated TSX request is invalid.");
        }
        sendJson(response, 200, generatePrimitiveTsx(body.document), origin);
        return;
      }
      if (pathname === "/api/studio/source-writeback/analyze" || pathname === "/api/studio/source-writeback/preview") {
        if (request.method !== "POST") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Source write-back analysis requires POST."), origin);
          return;
        }
        if (!sourceWriteback) {
          sendJson(response, 403, failure("UNAUTHORIZED", "Local source write-back is not enabled."), origin);
          return;
        }
        const body = parseSourceWritebackRequest(await readJsonBody(request, limits), limits);
        const relativeFile = mappedWritebackFile(body);
        if (relativeFile === undefined) {
          sendJson(
            response,
            200,
            {
              supported: false,
              reason: "NO_SOURCE_MAPPING",
              explanation: "The selected semantic node has no explicit source mapping.",
            },
            origin,
          );
          return;
        }
        const input = {
          relativeFile,
          document: body.document,
          sourceMap: body.sourceMap,
          patch: body.patch,
          patternAdapters: [metricGridSourceEditAdapter],
        };
        try {
          const result = pathname.endsWith("/preview")
            ? await sourceWriteback.preview(input)
            : await sourceWriteback.analyze(input);
          sendJson(response, 200, result, origin);
        } catch (error) {
          const securityRefusal =
            error instanceof Error && /symbolic link|escapes projectRoot|project-relative/u.test(error.message);
          sendJson(
            response,
            securityRefusal ? 422 : 200,
            {
              supported: false,
              reason: securityRefusal ? "PATH_MISMATCH" : "STALE_SOURCE",
              explanation: securityRefusal
                ? "Mapped source is not a regular file inside the configured project root."
                : "Mapped source is unavailable or changed; rebuild the source map before write-back.",
            },
            origin,
          );
        }
        return;
      }
      if (pathname === "/api/studio/source-writeback/apply") {
        if (request.method !== "POST") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Source write-back apply requires POST."), origin);
          return;
        }
        if (!sourceWriteback) {
          sendJson(response, 403, failure("UNAUTHORIZED", "Local source write-back is not enabled."), origin);
          return;
        }
        const body = parseApplyRequest(await readJsonBody(request, limits));
        try {
          sendJson(response, 200, await sourceWriteback.apply(body.token, body.confirmed), origin);
        } catch (error) {
          const stale = error instanceof Error && error.message.startsWith("STALE_SOURCE:");
          sendJson(
            response,
            stale ? 409 : 422,
            {
              applied: false,
              reason: stale ? "STALE_SOURCE" : "VALIDATION_FAILED",
              explanation: stale
                ? "Source changed after diff analysis. Preview a new diff before applying."
                : "Source write-back was not applied; the original file was preserved.",
            },
            origin,
          );
        }
        return;
      }
      if (pathname === "/api/studio/imports/owned-pptx") {
        if (request.method !== "POST") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Owned PPTX import requires POST."), origin);
          return;
        }
        const result = importResponse(
          await readOwnedPptx(await readPptxBody(request, limits), {
            maxTotalUncompressedBytes: Math.max(limits.maxImportBytes * 4, 128 * MEBIBYTE),
          }),
        );
        sendJson(response, result.ok || result.tier === "no-source" ? 200 : 422, result, origin);
        return;
      }
      if (pathname === "/api/studio/templates/inspect") {
        if (request.method !== "POST") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Template inspection requires POST."), origin);
          return;
        }
        const sourceBytes = Uint8Array.from(await readPptxBody(request, limits));
        const inspected = await inspectForeignPptxTemplate(Uint8Array.from(sourceBytes), {
          maxSourceBytes: limits.maxImportBytes,
          maxTotalUncompressedBytes: Math.max(limits.maxImportBytes * 4, 128 * MEBIBYTE),
        });
        if (inspected.status === "invalid") {
          const result: StudioTemplateInspectResponse = {
            ok: false,
            tier: "template-bridge",
            code: inspected.code,
            message: inspected.message,
            diagnostics: inspected.diagnostics,
          };
          sendJson(
            response,
            inspected.code === "TEMPLATE_LIMIT_EXCEEDED"
              ? 413
              : inspected.code === "TEMPLATE_RUNTIME_UNAVAILABLE"
                ? 503
                : 422,
            result,
            origin,
          );
          return;
        }
        const id = `t-${randomBytes(18).toString("base64url")}`;
        const session: StudioTemplateSession = {
          id,
          sourceBytes,
          spec: inspected.spec,
          previewSvg: inspected.previewSvg,
          adapter: inspected.adapter,
          createdAt: Date.now(),
        };
        templates.set(id, session);
        evictTemplates();
        const result: StudioTemplateInspectResponse = {
          ok: true,
          tier: "template-bridge",
          message: "PowerPoint template bridge — themes, layouts, and placeholders",
          templateId: id,
          spec: inspected.spec,
          previewSvg: inspected.previewSvg,
          originalUrl: `/api/studio/templates/${id}/original`,
          adapter: inspected.adapter,
        };
        sendJson(response, 201, result, origin);
        return;
      }
      const templateExportMatch = /^\/api\/studio\/templates\/([A-Za-z0-9][A-Za-z0-9_-]{0,127})\/export$/u.exec(
        pathname,
      );
      if (templateExportMatch) {
        if (request.method !== "POST") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Template export requires POST."), origin);
          return;
        }
        const id = templateExportMatch[1]!;
        const session = templates.get(id);
        if (!session) {
          sendJson(response, 404, failure("INVALID_REQUEST", "Template session was not found."), origin);
          return;
        }
        const body = await readJsonBody(request, limits);
        validateStringLimits(body, limits);
        if (!isStudioTemplateExportRequest(body))
          throw new StudioRequestError(400, "INVALID_REQUEST", "Template export request is invalid.");
        validateRequestLimits(
          {
            schemaVersion: 1,
            document: body.document,
            target: "wide",
            sourceRevision: body.document.provenance.revision,
          },
          limits,
        );
        const exported = await exportTemplateCopy(
          Uint8Array.from(session.sourceBytes),
          session.spec,
          body.binding,
          body.document,
          {
            maxSourceBytes: limits.maxImportBytes,
            maxImageBytes: limits.maxEmbeddedAssetBytes,
            maxTotalUncompressedBytes: Math.max(limits.maxImportBytes * 4, 128 * MEBIBYTE),
          },
        );
        if (exported.status === "invalid") {
          const result: StudioTemplateExportResponse = {
            ok: false,
            tier: "template-bridge",
            code: exported.code,
            message: exported.message,
            diagnostics: exported.diagnostics,
          };
          sendJson(
            response,
            exported.code === "STALE_TEMPLATE" || exported.code === "STALE_DOCUMENT"
              ? 409
              : exported.code === "TEMPLATE_LIMIT_EXCEEDED"
                ? 413
                : exported.code === "TEMPLATE_RUNTIME_UNAVAILABLE"
                  ? 503
                  : 422,
            result,
            origin,
          );
          return;
        }
        const result: StudioTemplateExportResponse = {
          ok: true,
          tier: "template-bridge",
          message: "Template bridge export — preserved copy",
          templateId: id,
          artifactUrl: `/api/studio/templates/${id}/artifact`,
          originalUrl: `/api/studio/templates/${id}/original`,
          report: exported.report,
          diagnostics: exported.diagnostics,
        };
        session.outputBytes = Uint8Array.from(exported.bytes);
        session.exportResponse = result;
        sendJson(response, 201, result, origin);
        return;
      }
      const templateArtifactMatch =
        /^\/api\/studio\/templates\/([A-Za-z0-9][A-Za-z0-9_-]{0,127})\/(original|artifact)$/u.exec(pathname);
      if (templateArtifactMatch) {
        if (request.method !== "GET" && request.method !== "HEAD" && request.method !== "DELETE") {
          sendJson(
            response,
            405,
            failure("INVALID_REQUEST", "Template artifact route supports GET, HEAD, and DELETE only."),
            origin,
          );
          return;
        }
        const id = templateArtifactMatch[1]!;
        const kind = templateArtifactMatch[2]! as "original" | "artifact";
        const session = templates.get(id);
        if (!session) {
          sendJson(response, 404, failure("INVALID_REQUEST", "Template artifact was not found."), origin);
          return;
        }
        if (request.method === "DELETE") {
          templates.delete(id);
          response.writeHead(204, responseHeaders(origin));
          response.end();
          return;
        }
        const bytes = kind === "original" ? session.sourceBytes : session.outputBytes;
        if (!bytes) {
          sendJson(response, 404, failure("INVALID_REQUEST", "Template artifact was not found."), origin);
          return;
        }
        response.writeHead(200, {
          "content-type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
          "content-length": String(bytes.byteLength),
          "content-disposition": `attachment; filename="${kind === "original" ? "original-template.pptx" : "template-bound-copy.pptx"}"`,
          ...responseHeaders(origin),
        });
        if (request.method === "HEAD") response.end();
        else response.end(Buffer.from(bytes));
        return;
      }
      if (pathname === "/api/studio/runs") {
        if (request.method !== "POST") {
          sendJson(response, 405, failure("INVALID_REQUEST", "Studio run creation requires POST."), origin);
          return;
        }
        const requestBody = parseRequest(await readJsonBody(request, limits), limits);
        const result = await enqueue(requestBody);
        sendJson(
          response,
          result.ok ? 201 : result.code === "REVISION_MISMATCH" ? 409 : result.code === "LIMIT_EXCEEDED" ? 413 : 422,
          result,
          origin,
        );
        return;
      }
      const runMatch = /^\/api\/studio\/runs\/([A-Za-z0-9][A-Za-z0-9_-]{0,127})$/u.exec(pathname);
      if (runMatch) {
        const id = runMatch[1]!;
        const run = runs.get(id);
        if (!run) {
          sendJson(response, 404, failure("INVALID_REQUEST", "Studio run was not found."), origin);
          return;
        }
        if (request.method === "GET" || request.method === "HEAD") {
          sendJson(
            response,
            200,
            {
              status: run.status,
              sourceRevision: run.sourceRevision,
              compiledRevision: run.compiledRevision,
              target: run.target,
              ...(currentRunByDocument.get(run.documentId) === run.id ? { current: true } : { current: false }),
            },
            origin,
          );
          return;
        }
        if (request.method === "DELETE") {
          if (run.status === "running") {
            sendJson(response, 409, failure("REVISION_MISMATCH", "Studio cannot delete a running compile."), origin);
            return;
          }
          await removeRun(run);
          response.writeHead(204, responseHeaders(origin));
          response.end();
          return;
        }
        sendJson(response, 405, failure("INVALID_REQUEST", "Studio route does not support this method."), origin);
        return;
      }
      const artifactMatch =
        /^\/api\/studio\/runs\/([A-Za-z0-9][A-Za-z0-9_-]{0,127})\/artifacts\/(pptx|html|manifest|diagnostics|layout|deckspec)$/u.exec(
          pathname,
        );
      if (artifactMatch) {
        if (request.method !== "GET" && request.method !== "HEAD") {
          sendJson(
            response,
            405,
            failure("INVALID_REQUEST", "Studio artifact route supports GET and HEAD only."),
            origin,
          );
          return;
        }
        const id = artifactMatch[1]!;
        const kind = artifactMatch[2]! as StudioArtifactKind;
        const run = runs.get(id);
        if (!run || run.status === "running") {
          sendJson(response, 404, failure("INVALID_REQUEST", "Studio artifact was not found."), origin);
          return;
        }
        const expected = artifactFiles[kind];
        const artifact = run.artifacts.find((item) => item.kind === kind);
        const path = resolve(run.directory, expected.filename);
        if (!artifact || artifact.path !== path || !isDirectChild(sessionDirectory, run.directory)) {
          sendJson(response, 404, failure("INVALID_REQUEST", "Studio artifact was not found."), origin);
          return;
        }
        const [directoryInfo, fileInfo] = await Promise.all([lstat(run.directory), lstat(path)]);
        if (directoryInfo.isSymbolicLink() || fileInfo.isSymbolicLink() || !fileInfo.isFile()) {
          sendJson(response, 404, failure("INVALID_REQUEST", "Studio artifact was not found."), origin);
          return;
        }
        const headers = {
          "content-type": artifact.mediaType,
          "content-length": String(fileInfo.size),
          "content-disposition": `${expected.disposition}; filename="${expected.filename}"`,
          ...responseHeaders(origin),
        };
        response.writeHead(200, headers);
        if (request.method === "HEAD") {
          response.end();
          return;
        }
        await pipeline(createReadStream(path), response);
        return;
      }
      sendJson(response, 404, failure("INVALID_REQUEST", "Studio route was not found."), origin);
    } catch (error) {
      if (response.headersSent) {
        response.destroy();
        return;
      }
      const origin = requestOrigin(request);
      const allowedOrigin = origin !== undefined && allowedOrigins.has(origin) ? origin : undefined;
      if (error instanceof StudioRequestError) {
        sendJson(response, error.status, failure(error.code, error.message), allowedOrigin);
        return;
      }
      sendJson(response, 500, failure("COMPILE_FAILED", "Studio request could not be completed."), allowedOrigin);
    }
  });
  const sockets = new Set<Socket>();
  server.on("connection", (socket) => {
    sockets.add(socket);
    socket.once("close", () => sockets.delete(socket));
  });

  try {
    await new Promise<void>((resolveListen, rejectListen) => {
      server.once("error", rejectListen);
      server.listen(port, host, () => {
        server.off("error", rejectListen);
        resolveListen();
      });
    });
  } catch (error) {
    await rm(sessionDirectory, { recursive: true, force: true });
    throw error;
  }
  const address = server.address();
  if (!address || typeof address === "string") {
    await new Promise<void>((resolveClose) => server.close(() => resolveClose()));
    await rm(sessionDirectory, { recursive: true, force: true });
    throw new Error("Unable to determine Studio server address.");
  }
  const url = `http://${host === "::1" ? `[${host}]` : host}:${address.port}`;
  allowedOrigins.add(url);
  const cleanupTimer = setInterval(
    () => void evictCompletedRuns().catch(() => undefined),
    Math.min(limits.runTtlMs, 60_000),
  );
  cleanupTimer.unref();

  const close = (): Promise<void> => {
    closePromise ??= (async () => {
      if (closed) return;
      closed = true;
      clearInterval(cleanupTimer);
      for (const job of pending.splice(0)) {
        settle(job, failure("LIMIT_EXCEEDED", "Studio server is closing.", job.request.sourceRevision));
      }
      testHooks?.onPendingJobCount?.(pending.length);
      if (active) settle(active, failure("LIMIT_EXCEEDED", "Studio server is closing.", active.request.sourceRevision));
      const serverClosed = new Promise<void>((resolveClose, rejectClose) => {
        server.close((error) => (error ? rejectClose(error) : resolveClose()));
      });
      const forceClose = setTimeout(() => {
        for (const socket of sockets) socket.destroy();
      }, limits.closeTimeoutMs);
      forceClose.unref();
      try {
        if (activeRender) await activeRender.terminate();
        if (activePromise) await activePromise.catch(() => undefined);
        for (const socket of sockets) socket.destroy();
        await serverClosed;
      } finally {
        clearTimeout(forceClose);
      }
      templates.clear();
      await rm(sessionDirectory, { recursive: true, force: true });
    })();
    return closePromise;
  };

  return {
    url,
    host,
    port: address.port,
    token,
    sessionDirectory,
    close,
  };
}

export function startStudioServer(options: StartStudioServerOptions = {}): Promise<StudioServerHandle> {
  return startStudioServerInternal(options);
}

/** @internal Private lifecycle seam for repository tests; not exported by the package entrypoint. */
export function startStudioServerForTesting(
  options: StartStudioServerOptions,
  hooks: StudioServerTestHooks,
): Promise<StudioServerHandle> {
  return startStudioServerInternal(options, hooks);
}
