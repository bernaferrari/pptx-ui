// Request validation and HTTP plumbing for the Studio server: limits, auth,
// bounded body readers and compile-request parsing. No server state lives here.
import { timingSafeEqual } from "node:crypto";
import type { IncomingMessage, ServerResponse } from "node:http";
import { isAbsolute, relative, resolve } from "node:path";
import type { Diagnostic } from "@pptx-ui/core";
import {
  parseStudioCompileRequest,
  type StudioCompileFailure,
  type StudioCompileRequest,
  type StudioOwnedPptxImportResponse,
} from "pptx-ui/studio-protocol";
import type { readOwnedPptx } from "pptx-ui/studio";

export const MEBIBYTE = 1024 * 1024;

export const defaultLimits = Object.freeze({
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

export class StudioRequestError extends Error {
  constructor(
    readonly status: number,
    readonly code: StudioCompileFailure["code"],
    message: string,
  ) {
    super(message);
    this.name = "StudioRequestError";
  }
}

export function normalizedLimits(input: StudioServerLimits | undefined): Required<StudioServerLimits> {
  const output = { ...defaultLimits, ...input };
  for (const [key, value] of Object.entries(output)) {
    if (!Number.isSafeInteger(value) || value <= 0)
      throw new Error(`Studio server limit ${key} must be a positive integer.`);
  }
  return output;
}

export function isLoopbackHost(host: string): host is "127.0.0.1" | "::1" {
  return host === "127.0.0.1" || host === "::1";
}

export function failure(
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

export function sanitizeDiagnostics(items: readonly Diagnostic[]): readonly Diagnostic[] {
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

export function isDirectChild(parent: string, candidate: string): boolean {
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

const validRunId = /^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/u;

export function runDirectory(sessionDirectory: string, runId: string): string {
  if (!validRunId.test(runId)) throw new Error("Invalid internal Studio run id.");
  const directory = resolve(sessionDirectory, runId);
  if (!isDirectChild(sessionDirectory, directory)) throw new Error("Studio run directory escaped its session root.");
  return directory;
}

export function requestOrigin(request: IncomingMessage): string | undefined {
  const origin = request.headers.origin;
  return typeof origin === "string" && origin.length > 0 ? origin : undefined;
}

export function validToken(request: IncomingMessage, token: string): boolean {
  const authorization = request.headers.authorization;
  if (typeof authorization !== "string" || !authorization.startsWith("Bearer ")) return false;
  const supplied = Buffer.from(authorization.slice("Bearer ".length));
  const expected = Buffer.from(token);
  return supplied.length === expected.length && timingSafeEqual(supplied, expected);
}

export function responseHeaders(origin?: string): Record<string, string> {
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

export function sendJson(response: ServerResponse, status: number, payload: unknown, origin?: string): void {
  const body = `${JSON.stringify(payload)}\n`;
  response.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    "content-length": String(Buffer.byteLength(body)),
    ...responseHeaders(origin),
  });
  response.end(body);
}

export function authorize(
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

export function readJsonBody(request: IncomingMessage, limits: Required<StudioServerLimits>): Promise<unknown> {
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

export function readPptxBody(request: IncomingMessage, limits: Required<StudioServerLimits>): Promise<Uint8Array> {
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

export function importResponse(result: Awaited<ReturnType<typeof readOwnedPptx>>): StudioOwnedPptxImportResponse {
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

export function encodedDataSize(source: string): number {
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

export function validateStringLimits(
  value: unknown,
  limits: Required<StudioServerLimits>,
  seen = new Set<object>(),
): void {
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

export function validateRequestLimits(request: StudioCompileRequest, limits: Required<StudioServerLimits>): void {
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

export function parseRequest(value: unknown, limits: Required<StudioServerLimits>): StudioCompileRequest {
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
