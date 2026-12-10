// Parsing for Studio source write-back requests. Pure functions, no server state.
import { isDeckSpec, isSourceMapSpec, type DeckPatch, type DeckSpec, type SourceMapSpec } from "@pptx-ui/core";
import { StudioRequestError, validateStringLimits, type StudioServerLimits } from "./studio-requests.js";

export interface StudioSourceWritebackRequest {
  readonly document: DeckSpec;
  readonly sourceMap: SourceMapSpec;
  readonly patch: DeckPatch;
}

export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

export function isWritebackOperation(value: unknown): boolean {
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

export function parseSourceWritebackRequest(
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

export function mappedWritebackFile(request: StudioSourceWritebackRequest): string | undefined {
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

export function parseApplyRequest(value: unknown): { readonly token: string; readonly confirmed: boolean } {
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
