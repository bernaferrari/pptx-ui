import { ENCODED_ELEMENT_KEY } from "@pptx-ui/core";
import type { DeckSpec, DeckSpecAsset } from "@pptx-ui/core";
import { DECK_SPEC_FORMAT, DECK_SPEC_SCHEMA_VERSION } from "@pptx-ui/core";
import { isPrimitiveType, type Diagnostic, type PrimitiveType } from "@pptx-ui/core";
import {
  isTemplateBindingSpec,
  isTemplateSpec,
  type TemplateBindingSpec,
  type TemplateDiagnostic,
  type TemplateDiagnosticCode,
  type TemplatePreservationReport,
  type TemplateSpec,
} from "./template-spec.js";

/**
 * Browser-safe contract between Studio and its loopback compiler service.
 *
 * This module deliberately contains only JSON data. It must never acquire Node
 * paths, renderer handles, stack traces, or source file contents.
 */
export type StudioTarget = "wide" | "standard" | "portrait";

export type StudioArtifactKind = "pptx" | "html" | "manifest" | "diagnostics" | "layout" | "deckspec";

export interface StudioCompileRequest {
  readonly schemaVersion: 1;
  readonly document: DeckSpec;
  readonly target: StudioTarget;
  readonly sourceRevision: string;
  /** Opaque logical draft/client identity used to isolate concurrent Studio tabs. */
  readonly documentKey?: string;
  readonly strict?: boolean;
}

export interface StudioArtifactDescriptor {
  readonly kind: StudioArtifactKind;
  /** A fixed, root-relative URL for an artifact belonging to this compile run. */
  readonly url: string;
  readonly mediaType: string;
  readonly bytes?: number;
}

export interface StudioCompileSuccess {
  readonly ok: true;
  readonly runId: string;
  readonly sourceRevision: string;
  readonly compiledRevision: string;
  readonly target: StudioTarget;
  readonly artifacts: readonly StudioArtifactDescriptor[];
  readonly diagnostics: readonly Diagnostic[];
  readonly stats: {
    readonly slideCount: number;
    readonly nodeCount: number;
    readonly textNodeCount: number;
    readonly overflowCount: number;
  };
}

export interface StudioCompileFailure {
  readonly ok: false;
  readonly sourceRevision?: string;
  readonly code: "INVALID_REQUEST" | "REVISION_MISMATCH" | "COMPILE_FAILED" | "LIMIT_EXCEEDED" | "UNAUTHORIZED";
  readonly message: string;
  readonly diagnostics?: readonly Diagnostic[];
}

export type StudioCompileResponse = StudioCompileSuccess | StudioCompileFailure;

export interface StudioOwnedPptxImportSuccess {
  readonly ok: true;
  readonly tier: "owned-pptx";
  readonly message: "PPTX UI-owned PPTX — lossless source round trip";
  readonly document: DeckSpec;
  readonly target: StudioTarget;
  readonly revision: string;
  readonly generator: Readonly<{ package: string; version: string }>;
  readonly slideCount: number;
}

export interface StudioOwnedPptxImportFailure {
  readonly ok: false;
  readonly tier: "no-source" | "invalid";
  readonly code: string;
  readonly message: string;
}

export type StudioOwnedPptxImportResponse = StudioOwnedPptxImportSuccess | StudioOwnedPptxImportFailure;

export interface StudioTemplateInspectSuccess {
  readonly ok: true;
  readonly tier: "template-bridge";
  readonly message: "PowerPoint template bridge — themes, layouts, and placeholders";
  readonly templateId: string;
  readonly spec: TemplateSpec;
  readonly previewSvg: string;
  readonly originalUrl: string;
  readonly adapter: Readonly<{ package: "@office-kit/pptx"; version: string }>;
}

export interface StudioTemplateFailure {
  readonly ok: false;
  readonly tier: "template-bridge";
  readonly code: TemplateDiagnosticCode;
  readonly message: string;
  readonly diagnostics: readonly TemplateDiagnostic[];
}

export type StudioTemplateInspectResponse = StudioTemplateInspectSuccess | StudioTemplateFailure;

export interface StudioTemplateExportRequest {
  readonly document: DeckSpec;
  readonly binding: TemplateBindingSpec;
}

export interface StudioTemplateExportSuccess {
  readonly ok: true;
  readonly tier: "template-bridge";
  readonly message: "Template bridge export — preserved copy";
  readonly templateId: string;
  readonly artifactUrl: string;
  readonly originalUrl: string;
  readonly report: TemplatePreservationReport;
  readonly diagnostics: readonly TemplateDiagnostic[];
}

export type StudioTemplateExportResponse = StudioTemplateExportSuccess | StudioTemplateFailure;

const targets = new Set<StudioTarget>(["wide", "standard", "portrait"]);
const artifactKinds = new Set<StudioArtifactKind>(["pptx", "html", "manifest", "diagnostics", "layout", "deckspec"]);
const connectorPoints = new Set(["top", "bottom", "left", "right", "center"]);
const connectorRoutings = new Set(["straight", "elbow", "curved"]);
const connectorDashes = new Set(["solid", "dash", "dot"]);
const connectorArrows = new Set(["none", "triangle", "stealth", "arrow", "diamond", "oval"]);
const connectorArrowSizes = new Set(["sm", "md", "lg"]);
const isNonNegative = (value: unknown): boolean =>
  value === undefined || (typeof value === "number" && Number.isFinite(value) && value >= 0);
const placeholderKinds = new Set(["body", "title", "media"]);
const compileRequestKeys = new Set(["schemaVersion", "document", "target", "sourceRevision", "documentKey", "strict"]);
const deckSpecKeys = new Set(["schemaVersion", "format", "structure", "data", "assets", "provenance"]);
const structureKeys = new Set(["rootId", "nodes"]);
const nodeKeys = new Set(["id", "type", "key", "props", "childIds"]);
const assetKeys = new Set(["src", "alt", "fit", "exportAs"]);
const imageFits = new Set(["contain", "cover", "fill"]);
const imageExports = new Set(["native", "safe-raster"]);
const provenanceKeys = new Set(["revision", "source"]);
const runId = /^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/u;

export class StudioProtocolValidationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "StudioProtocolValidationError";
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function hasOnlyKeys(value: Record<string, unknown>, allowed: ReadonlySet<string>): boolean {
  return Object.keys(value).every((key) => allowed.has(key));
}

function hasKeys(value: Record<string, unknown>, required: readonly string[]): boolean {
  return required.every((key) => Object.hasOwn(value, key));
}

function isJsonValue(value: unknown, seen = new Set<object>()): boolean {
  if (value === null || typeof value === "string" || typeof value === "boolean") return true;
  if (typeof value === "number") return Number.isFinite(value);
  if (Array.isArray(value)) {
    if (seen.has(value)) return false;
    seen.add(value);
    const valid = value.every((item) => isJsonValue(item, seen));
    seen.delete(value);
    return valid;
  }
  if (!isRecord(value) || seen.has(value)) return false;
  seen.add(value);
  const valid = Object.values(value).every((item) => isJsonValue(item, seen));
  seen.delete(value);
  return valid;
}

function isStableId(value: unknown): value is string {
  return typeof value === "string" && value.trim().length > 0 && value.length <= 128;
}

function isConnectorEndpoint(value: unknown): boolean {
  return (
    isRecord(value) &&
    typeof value.node === "string" &&
    value.node.length > 0 &&
    (value.point === undefined || (typeof value.point === "string" && connectorPoints.has(value.point))) &&
    isNonNegative(value.gap)
  );
}

function isValidConnectorProps(props: Record<string, unknown>): boolean {
  return (
    isConnectorEndpoint(props.from) &&
    isConnectorEndpoint(props.to) &&
    (props.routing === undefined || (typeof props.routing === "string" && connectorRoutings.has(props.routing))) &&
    (props.dash === undefined || (typeof props.dash === "string" && connectorDashes.has(props.dash))) &&
    (props.beginArrow === undefined ||
      (typeof props.beginArrow === "string" && connectorArrows.has(props.beginArrow))) &&
    (props.endArrow === undefined || (typeof props.endArrow === "string" && connectorArrows.has(props.endArrow))) &&
    (props.arrowSize === undefined ||
      (typeof props.arrowSize === "string" && connectorArrowSizes.has(props.arrowSize))) &&
    isNonNegative(props.gap) &&
    isNonNegative(props.radius) &&
    (props.width === undefined || typeof props.width === "number") &&
    (props.label === undefined || typeof props.label === "string")
  );
}

function isValidChartExtras(props: Record<string, unknown>): boolean {
  if (props.stacked !== undefined && typeof props.stacked !== "boolean") return false;
  if (props.xs === undefined) return true;
  if (!Array.isArray(props.xs) || !props.xs.every((x) => typeof x === "number" && Number.isFinite(x))) return false;
  return Array.isArray(props.categories) && props.xs.length === props.categories.length;
}

function isValidPagination(value: unknown): boolean {
  return (
    isRecord(value) &&
    typeof value.rowsPerPage === "number" &&
    Number.isInteger(value.rowsPerPage) &&
    value.rowsPerPage > 0 &&
    (value.splitPolicy === "split" || value.splitPolicy === "error") &&
    (value.continueHeader === undefined || typeof value.continueHeader === "boolean")
  );
}

function isValidPlaceholderSpec(value: unknown): boolean {
  if (!isRecord(value)) return false;
  if (typeof value.id !== "string" || value.id.length === 0) return false;
  if (!(typeof value.kind === "string" && placeholderKinds.has(value.kind))) return false;
  for (const key of ["x", "y", "width", "height"]) {
    const frame = value[key];
    if (typeof frame !== "number" || !Number.isFinite(frame)) return false;
    if ((key === "width" || key === "height") && frame <= 0) return false;
  }
  return true;
}

function isValidMasterSpec(value: unknown): boolean {
  if (!isRecord(value)) return false;
  if (typeof value.id !== "string" || value.id.length === 0) return false;
  if (typeof value.name !== "string") return false;
  if (typeof value.width !== "number" || !(value.width > 0)) return false;
  if (typeof value.height !== "number" || !(value.height > 0)) return false;
  if (!Array.isArray(value.children) || !value.children.every((entry) => isJsonValue(entry))) return false;
  if (value.placeholders !== undefined) {
    if (!Array.isArray(value.placeholders) || !value.placeholders.every(isValidPlaceholderSpec)) return false;
  }
  return true;
}

function hasSafeEmbeddedAssets(value: unknown): boolean {
  if (Array.isArray(value)) return value.every(hasSafeEmbeddedAssets);
  if (!isRecord(value)) return true;
  if (value[ENCODED_ELEMENT_KEY] === true) {
    if (!isPrimitiveType(value.type) || !isRecord(value.props) || !Array.isArray(value.children)) return false;
    if (value.type === "image") {
      const { src, alt, fit, exportAs } = value.props;
      if (!isDeckSpecAsset({ src, alt, fit, exportAs })) return false;
    }
  }
  return Object.values(value).every(hasSafeEmbeddedAssets);
}

/** Validates type-specific payload fields on a DeckSpec node's props. */
function isNodePropsValid(type: PrimitiveType, props: Record<string, unknown>): boolean {
  if (type === "connector") return isValidConnectorProps(props);
  if (type === "chart") return isValidChartExtras(props);
  if (type === "table" && props.pagination !== undefined) return isValidPagination(props.pagination);
  if (type === "deck" && props.masters !== undefined) {
    return Array.isArray(props.masters) && props.masters.every(isValidMasterSpec);
  }
  if (type === "slide") {
    if (
      props.reveals !== undefined &&
      (!Array.isArray(props.reveals) ||
        !props.reveals.every(
          (step) =>
            Array.isArray(step) && step.length > 0 && step.every((id) => typeof id === "string" && id.length > 0),
        ))
    )
      return false;
    if (props.master !== undefined && (typeof props.master !== "string" || props.master.length === 0)) return false;
    if (props.placeholderContent !== undefined) {
      if (!isRecord(props.placeholderContent)) return false;
      return Object.values(props.placeholderContent).every((entry) =>
        Array.isArray(entry) ? entry.every((item) => isJsonValue(item)) : isJsonValue(entry),
      );
    }
  }
  return true;
}

function validateDeckSpec(value: unknown): value is DeckSpec {
  if (!isRecord(value) || !hasOnlyKeys(value, deckSpecKeys)) return false;
  if (!hasKeys(value, ["schemaVersion", "format", "structure", "data", "assets", "provenance"])) return false;
  if (value.schemaVersion !== DECK_SPEC_SCHEMA_VERSION || value.format !== DECK_SPEC_FORMAT) return false;
  if (!isRecord(value.structure) || !hasOnlyKeys(value.structure, structureKeys)) return false;
  if (
    !hasKeys(value.structure, ["rootId", "nodes"]) ||
    !isStableId(value.structure.rootId) ||
    !isRecord(value.structure.nodes)
  )
    return false;
  if (!isRecord(value.data) || !isRecord(value.assets) || !isRecord(value.provenance)) return false;
  if (!hasOnlyKeys(value.provenance, provenanceKeys) || !hasKeys(value.provenance, ["revision"])) return false;
  if (typeof value.provenance.revision !== "string" || value.provenance.revision.length === 0) return false;
  if (value.provenance.source !== undefined && typeof value.provenance.source !== "string") return false;

  const nodes = value.structure.nodes;
  const parentCounts = new Map<string, number>();
  for (const [key, nodeValue] of Object.entries(nodes)) {
    if (!isStableId(key) || !isRecord(nodeValue) || !hasOnlyKeys(nodeValue, nodeKeys)) return false;
    if (!hasKeys(nodeValue, ["id", "type", "props", "childIds"])) return false;
    if (nodeValue.id !== key || !isPrimitiveType(nodeValue.type)) return false;
    if (nodeValue.key !== undefined && typeof nodeValue.key !== "string") return false;
    if (!isRecord(nodeValue.props) || !isJsonValue(nodeValue.props)) return false;
    if (!isNodePropsValid(nodeValue.type as PrimitiveType, nodeValue.props) || !hasSafeEmbeddedAssets(nodeValue.props))
      return false;
    if (nodeValue.type === "image" && Object.hasOwn(nodeValue.props, "src")) return false;
    if (!Array.isArray(nodeValue.childIds) || !nodeValue.childIds.every(isStableId)) return false;
    if (new Set(nodeValue.childIds).size !== nodeValue.childIds.length) return false;
    for (const childId of nodeValue.childIds) {
      if (!Object.hasOwn(nodes, childId) || childId === key) return false;
      parentCounts.set(childId, (parentCounts.get(childId) ?? 0) + 1);
    }
  }

  const root = nodes[value.structure.rootId];
  if (!isRecord(root) || root.type !== "deck" || parentCounts.has(value.structure.rootId)) return false;
  for (const id of Object.keys(nodes)) {
    if (id !== value.structure.rootId && parentCounts.get(id) !== 1) return false;
  }

  const visited = new Set<string>();
  const visiting = new Set<string>();
  function visit(id: string): boolean {
    if (visiting.has(id)) return false;
    if (visited.has(id)) return true;
    const node = nodes[id];
    if (!isRecord(node) || !Array.isArray(node.childIds)) return false;
    visiting.add(id);
    const valid = node.childIds.every(visit);
    visiting.delete(id);
    visited.add(id);
    return valid;
  }
  if (!visit(value.structure.rootId) || visited.size !== Object.keys(nodes).length) return false;

  for (const [id, data] of Object.entries(value.data)) {
    const node = nodes[id];
    if (
      !isStableId(id) ||
      !isRecord(node) ||
      (node.type !== "text" && node.type !== "notes") ||
      typeof data !== "string"
    )
      return false;
  }
  for (const [id, asset] of Object.entries(value.assets)) {
    const node = nodes[id];
    if (!isStableId(id) || !isRecord(node) || node.type !== "image" || !isDeckSpecAsset(asset)) return false;
  }
  return isJsonValue(value);
}

function isDeckSpecAsset(value: unknown): value is DeckSpecAsset {
  if (!isRecord(value) || !hasOnlyKeys(value, assetKeys) || !hasKeys(value, ["src"])) return false;
  if (typeof value.src !== "string" || value.src.length === 0 || value.src.length > 8_000_000) return false;
  // Studio requests are untrusted JSON. Local image references must stay
  // relative to the server's configured project root; absolute and traversal
  // forms would otherwise escape that boundary during renderer resolution.
  if (!/^data:/iu.test(value.src)) {
    if (/^(?:[A-Za-z]:[\\/]|[\\/]{1,2})/u.test(value.src)) return false;
    if (value.src.split(/[\\/]+/u).some((segment) => segment === "..")) return false;
  }
  return (
    (value.fit === undefined || (typeof value.fit === "string" && imageFits.has(value.fit))) &&
    (value.exportAs === undefined || (typeof value.exportAs === "string" && imageExports.has(value.exportAs))) &&
    (value.alt === undefined || typeof value.alt === "string")
  );
}

/** Throws a safe validation error when a value is not a Studio compile request. */
export function parseStudioCompileRequest(value: unknown): StudioCompileRequest {
  if (!isRecord(value) || !hasOnlyKeys(value, compileRequestKeys)) {
    throw new StudioProtocolValidationError("Studio compile request has unknown fields or is not an object.");
  }
  if (!hasKeys(value, ["schemaVersion", "document", "target", "sourceRevision"])) {
    throw new StudioProtocolValidationError("Studio compile request is missing a required field.");
  }
  if (!isJsonValue(value)) {
    throw new StudioProtocolValidationError("Studio compile request must contain JSON-safe values.");
  }
  if (value.schemaVersion !== 1)
    throw new StudioProtocolValidationError("Unsupported Studio compile request schema version.");
  if (!targets.has(value.target as StudioTarget))
    throw new StudioProtocolValidationError("Studio compile request target is invalid.");
  if (typeof value.sourceRevision !== "string" || value.sourceRevision.length === 0) {
    throw new StudioProtocolValidationError("Studio compile request sourceRevision is invalid.");
  }
  if (value.strict !== undefined && typeof value.strict !== "boolean") {
    throw new StudioProtocolValidationError("Studio compile request strict must be a boolean.");
  }
  if (value.documentKey !== undefined && (typeof value.documentKey !== "string" || !runId.test(value.documentKey))) {
    throw new StudioProtocolValidationError("Studio compile request documentKey is invalid.");
  }
  if (!validateDeckSpec(value.document)) {
    throw new StudioProtocolValidationError("Studio compile request document is not a valid DeckSpec graph.");
  }
  if (value.sourceRevision !== value.document.provenance.revision) {
    throw new StudioProtocolValidationError(
      "Studio compile request sourceRevision does not match document provenance.",
    );
  }
  return value as unknown as StudioCompileRequest;
}

export function isStudioCompileRequest(value: unknown): value is StudioCompileRequest {
  try {
    parseStudioCompileRequest(value);
    return true;
  } catch {
    return false;
  }
}

/** Returns true only for fixed, root-relative artifact URLs owned by a run. */
export function isStudioArtifactUrl(value: unknown, kind?: StudioArtifactKind): value is string {
  if (typeof value !== "string" || value.includes("..")) return false;
  const match =
    /^\/api\/studio\/runs\/([A-Za-z0-9][A-Za-z0-9_-]{0,127})\/artifacts\/(pptx|html|manifest|diagnostics|layout|deckspec)$/u.exec(
      value,
    );
  const matchedRunId = match?.[1];
  const matchedKind = match?.[2];
  return (
    matchedRunId !== undefined &&
    matchedKind !== undefined &&
    runId.test(matchedRunId) &&
    (kind === undefined || matchedKind === kind)
  );
}

export function isStudioArtifactDescriptor(value: unknown): value is StudioArtifactDescriptor {
  if (!isRecord(value) || !hasKeys(value, ["kind", "url", "mediaType"])) return false;
  if (!hasOnlyKeys(value, new Set(["kind", "url", "mediaType", "bytes"]))) return false;
  if (
    !artifactKinds.has(value.kind as StudioArtifactKind) ||
    !isStudioArtifactUrl(value.url, value.kind as StudioArtifactKind)
  )
    return false;
  return (
    typeof value.mediaType === "string" &&
    value.mediaType.length > 0 &&
    (value.bytes === undefined ||
      (typeof value.bytes === "number" && Number.isSafeInteger(value.bytes) && value.bytes >= 0))
  );
}

export function isStudioCompileResponse(value: unknown): value is StudioCompileResponse {
  if (!isRecord(value) || typeof value.ok !== "boolean") return false;
  if (value.ok === false) {
    const failureCodes = new Set<StudioCompileFailure["code"]>([
      "INVALID_REQUEST",
      "REVISION_MISMATCH",
      "COMPILE_FAILED",
      "LIMIT_EXCEEDED",
      "UNAUTHORIZED",
    ]);
    return (
      hasOnlyKeys(value, new Set(["ok", "sourceRevision", "code", "message", "diagnostics"])) &&
      typeof value.code === "string" &&
      failureCodes.has(value.code as StudioCompileFailure["code"]) &&
      typeof value.message === "string" &&
      (value.sourceRevision === undefined || typeof value.sourceRevision === "string") &&
      (value.diagnostics === undefined || Array.isArray(value.diagnostics))
    );
  }
  if (
    !hasOnlyKeys(
      value,
      new Set(["ok", "runId", "sourceRevision", "compiledRevision", "target", "artifacts", "diagnostics", "stats"]),
    )
  )
    return false;
  if (!hasKeys(value, ["runId", "sourceRevision", "compiledRevision", "target", "artifacts", "diagnostics", "stats"]))
    return false;
  if (
    typeof value.runId !== "string" ||
    !runId.test(value.runId) ||
    typeof value.sourceRevision !== "string" ||
    typeof value.compiledRevision !== "string"
  )
    return false;
  if (
    !targets.has(value.target as StudioTarget) ||
    !Array.isArray(value.artifacts) ||
    !value.artifacts.every(isStudioArtifactDescriptor)
  )
    return false;
  if (!Array.isArray(value.diagnostics) || !isRecord(value.stats)) return false;
  const stats = value.stats;
  const statNames = ["slideCount", "nodeCount", "textNodeCount", "overflowCount"] as const;
  return (
    hasOnlyKeys(stats, new Set(statNames)) &&
    statNames.every((name) => typeof stats[name] === "number" && Number.isSafeInteger(stats[name]) && stats[name] >= 0)
  );
}

export function isStudioOwnedPptxImportResponse(value: unknown): value is StudioOwnedPptxImportResponse {
  if (!isRecord(value) || typeof value.ok !== "boolean") return false;
  if (value.ok === false) {
    return (
      hasOnlyKeys(value, new Set(["ok", "tier", "code", "message"])) &&
      (value.tier === "no-source" || value.tier === "invalid") &&
      typeof value.code === "string" &&
      typeof value.message === "string"
    );
  }
  if (
    !hasOnlyKeys(value, new Set(["ok", "tier", "message", "document", "target", "revision", "generator", "slideCount"]))
  )
    return false;
  if (value.tier !== "owned-pptx" || value.message !== "PPTX UI-owned PPTX — lossless source round trip") return false;
  if (!validateDeckSpec(value.document) || !targets.has(value.target as StudioTarget)) return false;
  if (value.revision !== value.document.provenance.revision || !isRecord(value.generator)) return false;
  return (
    hasOnlyKeys(value.generator, new Set(["package", "version"])) &&
    typeof value.generator.package === "string" &&
    typeof value.generator.version === "string" &&
    typeof value.slideCount === "number" &&
    Number.isSafeInteger(value.slideCount) &&
    value.slideCount >= 0
  );
}

function isTemplateDiagnostic(value: unknown): value is TemplateDiagnostic {
  return (
    isRecord(value) &&
    typeof value.code === "string" &&
    (value.severity === "info" || value.severity === "warning" || value.severity === "error") &&
    typeof value.message === "string" &&
    (value.targetId === undefined || typeof value.targetId === "string")
  );
}

function isTemplateFailure(value: Record<string, unknown>): boolean {
  return (
    value.ok === false &&
    value.tier === "template-bridge" &&
    typeof value.code === "string" &&
    typeof value.message === "string" &&
    Array.isArray(value.diagnostics) &&
    value.diagnostics.every(isTemplateDiagnostic)
  );
}

/** Returns true only for fixed, root-relative template-session artifact URLs. */
export function isStudioTemplateArtifactUrl(value: unknown, artifact?: "original" | "artifact"): value is string {
  return (
    typeof value === "string" &&
    /^\/api\/studio\/templates\/[A-Za-z0-9][A-Za-z0-9_-]{0,127}\/(original|artifact)$/u.test(value) &&
    (artifact === undefined || value.endsWith(`/${artifact}`)) &&
    !value.includes("..")
  );
}

function isTemplateSchematic(svg: string): boolean {
  if (!/^<svg\s/u.test(svg) || !/(?:<\/svg>|\/>)$/u.test(svg)) return false;

  // This endpoint carries a schematic with rectangles and labels. Limit it
  // to the tags and attributes produced by the template renderer.
  const attributes = new Set([
    "xmlns",
    "viewBox",
    "role",
    "aria-label",
    "x",
    "y",
    "width",
    "height",
    "rx",
    "fill",
    "stroke",
    "stroke-dasharray",
    "font-family",
    "font-size",
  ]);
  let start = 0;
  for (const tag of svg.matchAll(/<[^<>]*>/gu)) {
    if (svg.slice(start, tag.index).includes("<")) return false;
    start = tag.index + tag[0].length;
    const opening = /^<(?:svg|rect|text)(?=\s|\/?>)(.*?)(?:\/?>)$/u.exec(tag[0]);
    if (!opening) {
      if (!/^<\/(?:svg|text)>$/u.test(tag[0])) return false;
      continue;
    }
    const fields = opening[1] ?? "";
    if (!/^(?:\s+[a-zA-Z-]+="[^"<>]*")*\s*$/u.test(fields)) return false;
    for (const field of fields.matchAll(/([a-zA-Z-]+)="([^"]*)"/gu)) {
      if (!attributes.has(field[1] ?? "")) return false;
      if ((field[1] === "fill" || field[1] === "stroke") && !/^#[0-9a-f]{3,6}$/iu.test(field[2] ?? "")) return false;
    }
  }
  return start === svg.length;
}

export function isStudioTemplateInspectResponse(value: unknown): value is StudioTemplateInspectResponse {
  if (!isRecord(value) || typeof value.ok !== "boolean") return false;
  if (value.ok === false) return isTemplateFailure(value);
  return (
    value.tier === "template-bridge" &&
    value.message === "PowerPoint template bridge — themes, layouts, and placeholders" &&
    typeof value.templateId === "string" &&
    runId.test(value.templateId) &&
    isTemplateSpec(value.spec) &&
    typeof value.previewSvg === "string" &&
    isTemplateSchematic(value.previewSvg) &&
    isStudioTemplateArtifactUrl(value.originalUrl, "original") &&
    isRecord(value.adapter) &&
    value.adapter.package === "@office-kit/pptx" &&
    typeof value.adapter.version === "string"
  );
}

export function isStudioTemplateExportRequest(value: unknown): value is StudioTemplateExportRequest {
  return (
    isRecord(value) &&
    Object.keys(value).every((key) => key === "document" || key === "binding") &&
    validateDeckSpec(value.document) &&
    isTemplateBindingSpec(value.binding)
  );
}

function isPreservationEntry(value: unknown): boolean {
  return (
    isRecord(value) &&
    typeof value.name === "string" &&
    value.name.length > 0 &&
    !value.name.includes("..") &&
    (value.beforeSha256 === undefined ||
      (typeof value.beforeSha256 === "string" && /^[a-f0-9]{64}$/u.test(value.beforeSha256))) &&
    (value.afterSha256 === undefined ||
      (typeof value.afterSha256 === "string" && /^[a-f0-9]{64}$/u.test(value.afterSha256)))
  );
}

function isPreservationReport(value: unknown): value is TemplatePreservationReport {
  return (
    isRecord(value) &&
    typeof value.sourceHash === "string" &&
    /^sha256:[a-f0-9]{64}$/u.test(value.sourceHash) &&
    typeof value.outputHash === "string" &&
    /^sha256:[a-f0-9]{64}$/u.test(value.outputHash) &&
    [value.changed, value.added, value.removed, value.untouched].every(
      (items) => Array.isArray(items) && items.every(isPreservationEntry),
    )
  );
}

export function isStudioTemplateExportResponse(value: unknown): value is StudioTemplateExportResponse {
  if (!isRecord(value) || typeof value.ok !== "boolean") return false;
  if (value.ok === false) return isTemplateFailure(value);
  return (
    value.tier === "template-bridge" &&
    value.message === "Template bridge export — preserved copy" &&
    typeof value.templateId === "string" &&
    runId.test(value.templateId) &&
    isStudioTemplateArtifactUrl(value.artifactUrl, "artifact") &&
    isStudioTemplateArtifactUrl(value.originalUrl, "original") &&
    isPreservationReport(value.report) &&
    Array.isArray(value.diagnostics) &&
    value.diagnostics.every(isTemplateDiagnostic)
  );
}
