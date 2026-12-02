import type { DeckSpec } from "./deckspec.js";

export const TEMPLATE_SPEC_SCHEMA_VERSION = 1 as const;
export const TEMPLATE_SPEC_FORMAT = "pptx-ui-template/v1" as const;
export const TEMPLATE_BINDING_SCHEMA_VERSION = 1 as const;
export const TEMPLATE_BINDING_FORMAT = "pptx-ui-template-binding/v1" as const;

export type TemplateDiagnosticCode =
  | "TEMPLATE_RUNTIME_UNAVAILABLE"
  | "UNSUPPORTED_ENCRYPTED_FILE"
  | "UNSUPPORTED_MACRO_FILE"
  | "MALFORMED_TEMPLATE"
  | "TEMPLATE_LIMIT_EXCEEDED"
  | "MISSING_LAYOUT"
  | "AMBIGUOUS_PLACEHOLDER"
  | "MISSING_PLACEHOLDER"
  | "INVALID_BINDING_KIND"
  | "STALE_TEMPLATE"
  | "STALE_DOCUMENT"
  | "CONTENT_OVER_BUDGET"
  | "FONT_NOT_AVAILABLE"
  | "UNKNOWN_CONTENT_PRESERVED";

export interface TemplateDiagnostic {
  readonly code: TemplateDiagnosticCode;
  readonly severity: "info" | "warning" | "error";
  readonly message: string;
  readonly targetId?: string;
}

export interface TemplateBounds {
  /** Canonical presentation points. */
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export type TemplateContentKind = "text" | "image" | "chart" | "table";
export type TemplatePlaceholderSupport = "supported" | "metadata-only";

export interface TemplatePlaceholderSpec {
  readonly id: string;
  readonly masterId: string;
  readonly layoutId: string;
  readonly name: string;
  readonly type: string;
  readonly bounds: TemplateBounds;
  readonly acceptedContentKinds: readonly TemplateContentKind[];
  readonly support: TemplatePlaceholderSupport;
  readonly required: boolean;
  readonly maxCharacters?: number;
  /** Stable public-library placeholder index; never an OOXML fragment. */
  readonly sourceIndex: number;
}

export interface TemplateLayoutSpec {
  readonly id: string;
  readonly masterId: string;
  readonly name: string;
  readonly type: string;
  readonly background: Readonly<{
    kind: "none" | "solid" | "gradient" | "pattern" | "image" | "unknown";
    color?: string;
  }>;
  readonly placeholderIds: readonly string[];
  readonly support: "supported" | "metadata-only";
}

export interface TemplateMasterSpec {
  readonly id: string;
  readonly name: string;
  readonly layoutIds: readonly string[];
}

export interface TemplateFontSpec {
  readonly family: string;
  readonly roles: readonly ("major" | "minor" | "east-asian" | "complex-script")[];
  readonly embedded: boolean;
  readonly redistributable: false;
}

export interface TemplateSpec {
  readonly schemaVersion: typeof TEMPLATE_SPEC_SCHEMA_VERSION;
  readonly format: typeof TEMPLATE_SPEC_FORMAT;
  readonly templateHash: string;
  readonly document: Readonly<{
    title?: string;
    creator?: string;
    slideCount: number;
    sourceBytes: number;
  }>;
  readonly slideSize: Readonly<{ width: number; height: number }>;
  readonly theme: Readonly<{
    name: string;
    colors: Readonly<Record<string, string>>;
  }> | null;
  readonly fonts: readonly TemplateFontSpec[];
  readonly masters: readonly TemplateMasterSpec[];
  readonly layouts: readonly TemplateLayoutSpec[];
  readonly placeholders: readonly TemplatePlaceholderSpec[];
  readonly diagnostics: readonly TemplateDiagnostic[];
}

export type TemplateBindingOperation = "set-text" | "set-image";

export interface TemplateBindingEntry {
  readonly nodeId: string;
  readonly placeholderId: string;
  readonly operation: TemplateBindingOperation;
}

export interface TemplateBindingSpec {
  readonly schemaVersion: typeof TEMPLATE_BINDING_SCHEMA_VERSION;
  readonly format: typeof TEMPLATE_BINDING_FORMAT;
  readonly templateHash: string;
  readonly sourceRevision: string;
  readonly layoutId: string;
  readonly bindings: readonly TemplateBindingEntry[];
}

export interface TemplateBindingValidationResult {
  readonly ok: boolean;
  readonly diagnostics: readonly TemplateDiagnostic[];
}

export interface TemplatePartReportEntry {
  readonly name: string;
  readonly beforeSha256?: string;
  readonly afterSha256?: string;
}

export interface TemplatePreservationReport {
  readonly sourceHash: string;
  readonly outputHash: string;
  readonly changed: readonly TemplatePartReportEntry[];
  readonly added: readonly TemplatePartReportEntry[];
  readonly removed: readonly TemplatePartReportEntry[];
  readonly untouched: readonly TemplatePartReportEntry[];
}

const stableId = /^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$/u;
const sha256 = /^sha256:[a-f0-9]{64}$/u;
const templateKinds = new Set<TemplateContentKind>(["text", "image", "chart", "table"]);
const bindingOperations = new Set<TemplateBindingOperation>(["set-text", "set-image"]);
const diagnosticCodes = new Set<TemplateDiagnosticCode>([
  "TEMPLATE_RUNTIME_UNAVAILABLE",
  "UNSUPPORTED_ENCRYPTED_FILE",
  "UNSUPPORTED_MACRO_FILE",
  "MALFORMED_TEMPLATE",
  "TEMPLATE_LIMIT_EXCEEDED",
  "MISSING_LAYOUT",
  "AMBIGUOUS_PLACEHOLDER",
  "MISSING_PLACEHOLDER",
  "INVALID_BINDING_KIND",
  "STALE_TEMPLATE",
  "STALE_DOCUMENT",
  "CONTENT_OVER_BUDGET",
  "FONT_NOT_AVAILABLE",
  "UNKNOWN_CONTENT_PRESERVED",
]);

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function hasOnlyKeys(value: Record<string, unknown>, keys: readonly string[]): boolean {
  const allowed = new Set(keys);
  return Object.keys(value).every((key) => allowed.has(key));
}

function finiteNonnegative(value: unknown): value is number {
  return typeof value === "number" && Number.isFinite(value) && value >= 0;
}

function validDiagnostic(value: unknown): value is TemplateDiagnostic {
  if (
    !isRecord(value) ||
    !hasOnlyKeys(value, ["code", "severity", "message", "targetId"]) ||
    typeof value.code !== "string" ||
    !diagnosticCodes.has(value.code as TemplateDiagnosticCode) ||
    typeof value.message !== "string"
  )
    return false;
  return (
    (value.severity === "info" || value.severity === "warning" || value.severity === "error") &&
    (value.targetId === undefined || (typeof value.targetId === "string" && stableId.test(value.targetId)))
  );
}

/** Strict JSON contract guard; raw OOXML and adapter objects cannot satisfy it. */
export function isTemplateSpec(value: unknown): value is TemplateSpec {
  if (
    !isRecord(value) ||
    !hasOnlyKeys(value, [
      "schemaVersion",
      "format",
      "templateHash",
      "document",
      "slideSize",
      "theme",
      "fonts",
      "masters",
      "layouts",
      "placeholders",
      "diagnostics",
    ]) ||
    value.schemaVersion !== TEMPLATE_SPEC_SCHEMA_VERSION ||
    value.format !== TEMPLATE_SPEC_FORMAT
  )
    return false;
  if (typeof value.templateHash !== "string" || !sha256.test(value.templateHash)) return false;
  if (
    !isRecord(value.document) ||
    !hasOnlyKeys(value.document, ["title", "creator", "slideCount", "sourceBytes"]) ||
    !isRecord(value.slideSize) ||
    !hasOnlyKeys(value.slideSize, ["width", "height"])
  )
    return false;
  if (!Number.isSafeInteger(value.document.slideCount) || (value.document.slideCount as number) < 0) return false;
  if (!Number.isSafeInteger(value.document.sourceBytes) || (value.document.sourceBytes as number) < 0) return false;
  if (value.document.title !== undefined && typeof value.document.title !== "string") return false;
  if (value.document.creator !== undefined && typeof value.document.creator !== "string") return false;
  if (
    !finiteNonnegative(value.slideSize.width) ||
    !finiteNonnegative(value.slideSize.height) ||
    value.slideSize.width === 0 ||
    value.slideSize.height === 0
  )
    return false;
  if (value.theme !== null) {
    if (
      !isRecord(value.theme) ||
      !hasOnlyKeys(value.theme, ["name", "colors"]) ||
      typeof value.theme.name !== "string" ||
      !isRecord(value.theme.colors)
    )
      return false;
    if (
      !Object.values(value.theme.colors).every((color) => typeof color === "string" && /^#[A-Fa-f0-9]{6}$/u.test(color))
    )
      return false;
  }
  if (
    !Array.isArray(value.fonts) ||
    !Array.isArray(value.masters) ||
    !Array.isArray(value.layouts) ||
    !Array.isArray(value.placeholders) ||
    !Array.isArray(value.diagnostics)
  )
    return false;
  if (!value.diagnostics.every(validDiagnostic)) return false;

  const masterIds = new Set<string>();
  for (const item of value.masters) {
    if (
      !isRecord(item) ||
      !hasOnlyKeys(item, ["id", "name", "layoutIds"]) ||
      typeof item.id !== "string" ||
      !stableId.test(item.id) ||
      masterIds.has(item.id)
    )
      return false;
    if (
      typeof item.name !== "string" ||
      !Array.isArray(item.layoutIds) ||
      !item.layoutIds.every((id) => typeof id === "string" && stableId.test(id))
    )
      return false;
    masterIds.add(item.id);
  }
  const layoutIds = new Set<string>();
  for (const item of value.layouts) {
    if (
      !isRecord(item) ||
      !hasOnlyKeys(item, ["id", "masterId", "name", "type", "background", "placeholderIds", "support"]) ||
      typeof item.id !== "string" ||
      !stableId.test(item.id) ||
      layoutIds.has(item.id)
    )
      return false;
    if (
      typeof item.masterId !== "string" ||
      !masterIds.has(item.masterId) ||
      typeof item.name !== "string" ||
      typeof item.type !== "string"
    )
      return false;
    if (
      !isRecord(item.background) ||
      !hasOnlyKeys(item.background, ["kind", "color"]) ||
      !["none", "solid", "gradient", "pattern", "image", "unknown"].includes(String(item.background.kind))
    )
      return false;
    if (
      item.background.color !== undefined &&
      (typeof item.background.color !== "string" || !/^#[A-Fa-f0-9]{6}$/u.test(item.background.color))
    )
      return false;
    if (
      !Array.isArray(item.placeholderIds) ||
      !item.placeholderIds.every((id) => typeof id === "string" && stableId.test(id))
    )
      return false;
    if (item.support !== "supported" && item.support !== "metadata-only") return false;
    layoutIds.add(item.id);
  }
  const placeholderIds = new Set<string>();
  for (const item of value.placeholders) {
    if (
      !isRecord(item) ||
      !hasOnlyKeys(item, [
        "id",
        "masterId",
        "layoutId",
        "name",
        "type",
        "bounds",
        "acceptedContentKinds",
        "support",
        "required",
        "maxCharacters",
        "sourceIndex",
      ]) ||
      typeof item.id !== "string" ||
      !stableId.test(item.id) ||
      placeholderIds.has(item.id)
    )
      return false;
    if (
      typeof item.masterId !== "string" ||
      !masterIds.has(item.masterId) ||
      typeof item.layoutId !== "string" ||
      !layoutIds.has(item.layoutId)
    )
      return false;
    if (
      typeof item.name !== "string" ||
      typeof item.type !== "string" ||
      !isRecord(item.bounds) ||
      !hasOnlyKeys(item.bounds, ["x", "y", "width", "height"])
    )
      return false;
    if (
      ![item.bounds.x, item.bounds.y, item.bounds.width, item.bounds.height].every(finiteNonnegative) ||
      item.bounds.width === 0 ||
      item.bounds.height === 0
    )
      return false;
    if (
      !Array.isArray(item.acceptedContentKinds) ||
      !item.acceptedContentKinds.every((kind) => templateKinds.has(kind as TemplateContentKind))
    )
      return false;
    if (item.support !== "supported" && item.support !== "metadata-only") return false;
    if (
      typeof item.required !== "boolean" ||
      !Number.isSafeInteger(item.sourceIndex) ||
      (item.sourceIndex as number) < 0
    )
      return false;
    if (
      item.maxCharacters !== undefined &&
      (!Number.isSafeInteger(item.maxCharacters) || (item.maxCharacters as number) <= 0)
    )
      return false;
    placeholderIds.add(item.id);
  }
  for (const master of value.masters) {
    if (!(master as unknown as TemplateMasterSpec).layoutIds.every((id) => layoutIds.has(id))) return false;
  }
  for (const layout of value.layouts) {
    if (!(layout as unknown as TemplateLayoutSpec).placeholderIds.every((id) => placeholderIds.has(id))) return false;
  }
  return value.fonts.every(
    (font) =>
      isRecord(font) &&
      hasOnlyKeys(font, ["family", "roles", "embedded", "redistributable"]) &&
      typeof font.family === "string" &&
      font.family.length > 0 &&
      Array.isArray(font.roles) &&
      font.roles.every((role) => ["major", "minor", "east-asian", "complex-script"].includes(String(role))) &&
      typeof font.embedded === "boolean" &&
      font.redistributable === false,
  );
}

export function isTemplateBindingSpec(value: unknown): value is TemplateBindingSpec {
  if (
    !isRecord(value) ||
    !hasOnlyKeys(value, ["schemaVersion", "format", "templateHash", "sourceRevision", "layoutId", "bindings"]) ||
    value.schemaVersion !== TEMPLATE_BINDING_SCHEMA_VERSION ||
    value.format !== TEMPLATE_BINDING_FORMAT
  )
    return false;
  if (
    typeof value.templateHash !== "string" ||
    !sha256.test(value.templateHash) ||
    typeof value.sourceRevision !== "string" ||
    value.sourceRevision.length === 0 ||
    typeof value.layoutId !== "string" ||
    !stableId.test(value.layoutId) ||
    !Array.isArray(value.bindings)
  )
    return false;
  const nodeIds = new Set<string>();
  const placeholderIds = new Set<string>();
  return value.bindings.every((entry) => {
    if (
      !isRecord(entry) ||
      !hasOnlyKeys(entry, ["nodeId", "placeholderId", "operation"]) ||
      typeof entry.nodeId !== "string" ||
      !stableId.test(entry.nodeId) ||
      typeof entry.placeholderId !== "string" ||
      !stableId.test(entry.placeholderId) ||
      !bindingOperations.has(entry.operation as TemplateBindingOperation)
    )
      return false;
    if (nodeIds.has(entry.nodeId) || placeholderIds.has(entry.placeholderId)) return false;
    nodeIds.add(entry.nodeId);
    placeholderIds.add(entry.placeholderId);
    return true;
  });
}

/** Validates explicit bindings against the current template and DeckSpec. */
export function validateTemplateBindings(
  template: TemplateSpec,
  binding: TemplateBindingSpec,
  document: DeckSpec,
): TemplateBindingValidationResult {
  const diagnostics: TemplateDiagnostic[] = [];
  if (binding.templateHash !== template.templateHash)
    diagnostics.push({
      code: "STALE_TEMPLATE",
      severity: "error",
      message: "Template binding targets a different source package.",
    });
  if (binding.sourceRevision !== document.provenance.revision)
    diagnostics.push({
      code: "STALE_DOCUMENT",
      severity: "error",
      message: "Template binding targets an older DeckSpec revision.",
    });
  const layout = template.layouts.find((item) => item.id === binding.layoutId);
  if (!layout)
    diagnostics.push({
      code: "MISSING_LAYOUT",
      severity: "error",
      message: "Selected template layout is unavailable.",
      targetId: binding.layoutId,
    });
  const placeholderById = new Map(template.placeholders.map((item) => [item.id, item]));
  const seenNodes = new Set<string>();
  const seenPlaceholders = new Set<string>();
  for (const entry of binding.bindings) {
    if (seenNodes.has(entry.nodeId) || seenPlaceholders.has(entry.placeholderId)) {
      diagnostics.push({
        code: "AMBIGUOUS_PLACEHOLDER",
        severity: "error",
        message: "Bindings must map each node and placeholder at most once.",
        targetId: entry.placeholderId,
      });
      continue;
    }
    seenNodes.add(entry.nodeId);
    seenPlaceholders.add(entry.placeholderId);
    const node = document.structure.nodes[entry.nodeId];
    const placeholder = placeholderById.get(entry.placeholderId);
    if (!node) {
      diagnostics.push({
        code: "MISSING_PLACEHOLDER",
        severity: "error",
        message: `DeckSpec node ${entry.nodeId} is unavailable.`,
        targetId: entry.nodeId,
      });
      continue;
    }
    if (!placeholder || placeholder.layoutId !== binding.layoutId) {
      diagnostics.push({
        code: "MISSING_PLACEHOLDER",
        severity: "error",
        message: `Template placeholder ${entry.placeholderId} is unavailable on the selected layout.`,
        targetId: entry.placeholderId,
      });
      continue;
    }
    const expectedKind: TemplateContentKind = entry.operation === "set-text" ? "text" : "image";
    if (
      !placeholder.acceptedContentKinds.includes(expectedKind) ||
      placeholder.support !== "supported" ||
      (entry.operation === "set-text" ? node.type !== "text" : node.type !== "image")
    ) {
      diagnostics.push({
        code: "INVALID_BINDING_KIND",
        severity: "error",
        message: `${entry.operation} is incompatible with ${entry.nodeId} and ${entry.placeholderId}.`,
        targetId: entry.placeholderId,
      });
      continue;
    }
    if (entry.operation === "set-text" && placeholder.maxCharacters !== undefined) {
      const value = document.data[entry.nodeId];
      const text = typeof value === "string" ? value : "";
      if (text.length > placeholder.maxCharacters)
        diagnostics.push({
          code: "CONTENT_OVER_BUDGET",
          severity: "error",
          message: `${entry.nodeId} exceeds the placeholder's ${placeholder.maxCharacters}-character budget.`,
          targetId: entry.nodeId,
        });
    }
  }
  if (layout) {
    const bound = new Set(binding.bindings.map((entry) => entry.placeholderId));
    for (const id of layout.placeholderIds) {
      const placeholder = placeholderById.get(id);
      if (placeholder?.required && placeholder.support === "supported" && !bound.has(id)) {
        diagnostics.push({
          code: "MISSING_PLACEHOLDER",
          severity: "error",
          message: `Required placeholder ${placeholder.name} is not bound.`,
          targetId: id,
        });
      }
    }
  }
  return Object.freeze({
    ok: !diagnostics.some((item) => item.severity === "error"),
    diagnostics: Object.freeze(diagnostics),
  });
}
