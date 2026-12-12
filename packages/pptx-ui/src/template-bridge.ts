import { createHash } from "node:crypto";
import JSZip from "jszip";
import { XMLParser } from "fast-xml-parser";
import { type DeckSpec } from "@pptx-ui/core";
import {
  isTemplateBindingSpec,
  isTemplateSpec,
  validateTemplateBindings,
  TEMPLATE_BINDING_FORMAT,
  TEMPLATE_BINDING_SCHEMA_VERSION,
  TEMPLATE_SPEC_FORMAT,
  TEMPLATE_SPEC_SCHEMA_VERSION,
  type TemplateBindingSpec,
  type TemplateBounds,
  type TemplateDiagnostic,
  type TemplateDiagnosticCode,
  type TemplateFontSpec,
  type TemplateLayoutSpec,
  type TemplateMasterSpec,
  type TemplatePartReportEntry,
  type TemplatePlaceholderSpec,
  type TemplatePreservationReport,
  type TemplateSpec,
} from "./studio-protocol/index.js";
import { inspectPptxZip, type OwnedPptxSafetyLimits } from "pptx-ui/render-pptx";

const OFFICE_KIT_VERSION = "0.30.0" as const;
const EMU_PER_POINT = 12_700;
const CFB_MAGIC = Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const xmlParser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "@_" });

type OfficeKit = typeof import("@office-kit/pptx");
type OfficePresentation = import("@office-kit/pptx").PresentationData;

export interface TemplateBridgeLimits extends OwnedPptxSafetyLimits {
  readonly maxSourceBytes?: number;
  readonly maxLayouts?: number;
  readonly maxPlaceholders?: number;
  readonly maxBindingEntries?: number;
  readonly maxImageBytes?: number;
}

const defaultLimits: Required<TemplateBridgeLimits> = Object.freeze({
  maxSourceBytes: 64 * 1024 * 1024,
  maxEntries: 2_048,
  maxEntryUncompressedBytes: 32 * 1024 * 1024,
  maxTotalUncompressedBytes: 128 * 1024 * 1024,
  maxDecompressionRatio: 200,
  maxEnvelopeBytes: 7 * 1024 * 1024,
  maxPayloadBytes: 5 * 1024 * 1024,
  maxLayouts: 256,
  maxPlaceholders: 2_048,
  maxBindingEntries: 128,
  maxImageBytes: 16 * 1024 * 1024,
});

export interface TemplateInspectionSuccess {
  readonly status: "ok";
  readonly spec: TemplateSpec;
  /** Safe schematic generated from TemplateSpec bounds, never foreign markup. */
  readonly previewSvg: string;
  readonly adapter: Readonly<{ package: "@office-kit/pptx"; version: typeof OFFICE_KIT_VERSION }>;
}

export interface TemplateBridgeFailure {
  readonly status: "invalid";
  readonly code: TemplateDiagnosticCode;
  readonly message: string;
  readonly diagnostics: readonly TemplateDiagnostic[];
}

export type TemplateInspectionResult = TemplateInspectionSuccess | TemplateBridgeFailure;

export interface TemplateExportSuccess {
  readonly status: "ok";
  readonly bytes: Uint8Array;
  readonly report: TemplatePreservationReport;
  readonly diagnostics: readonly TemplateDiagnostic[];
}

export type TemplateExportResult = TemplateExportSuccess | TemplateBridgeFailure;

function limits(input: TemplateBridgeLimits): Required<TemplateBridgeLimits> {
  return { ...defaultLimits, ...input };
}

function failure(code: TemplateDiagnosticCode, message: string): TemplateBridgeFailure {
  const diagnostic = Object.freeze({ code, severity: "error" as const, message });
  return Object.freeze({ status: "invalid", code, message, diagnostics: Object.freeze([diagnostic]) });
}

function versionParts(version: string): readonly number[] | undefined {
  const match = /^(\d+)\.(\d+)\.(\d+)/u.exec(version);
  return match ? match.slice(1).map(Number) : undefined;
}

/** The optional adapter does not change the repository-wide Node >=20 contract. */
export function templateBridgeRuntimeSupport(
  version = process.versions.node,
): Readonly<{ supported: boolean; required: ">=22.18.0"; actual: string }> {
  const parsed = versionParts(version);
  const supported =
    parsed !== undefined &&
    (parsed[0]! > 22 || (parsed[0] === 22 && (parsed[1]! > 18 || (parsed[1] === 18 && parsed[2]! >= 0))));
  return Object.freeze({ supported, required: ">=22.18.0", actual: version });
}

async function officeKit(): Promise<OfficeKit | TemplateBridgeFailure> {
  const runtime = templateBridgeRuntimeSupport();
  if (!runtime.supported)
    return failure(
      "TEMPLATE_RUNTIME_UNAVAILABLE",
      `The optional template bridge requires Node ${runtime.required}; current runtime is ${runtime.actual}.`,
    );
  try {
    return await import("@office-kit/pptx");
  } catch {
    return failure("TEMPLATE_RUNTIME_UNAVAILABLE", "The optional @office-kit/pptx 0.30.0 adapter is not installed.");
  }
}

function startsWith(bytes: Uint8Array, prefix: Uint8Array): boolean {
  return bytes.byteLength >= prefix.byteLength && prefix.every((value, index) => bytes[index] === value);
}

function zipLimits(value: Required<TemplateBridgeLimits>): OwnedPptxSafetyLimits {
  return {
    maxEntries: value.maxEntries,
    maxEntryUncompressedBytes: value.maxEntryUncompressedBytes,
    maxTotalUncompressedBytes: value.maxTotalUncompressedBytes,
    maxDecompressionRatio: value.maxDecompressionRatio,
    maxEnvelopeBytes: value.maxEnvelopeBytes,
    maxPayloadBytes: value.maxPayloadBytes,
  };
}

async function validatePackage(
  bytes: Uint8Array,
  value: Required<TemplateBridgeLimits>,
): Promise<TemplateBridgeFailure | undefined> {
  if (bytes.byteLength > value.maxSourceBytes)
    return failure("TEMPLATE_LIMIT_EXCEEDED", `Template exceeds the ${value.maxSourceBytes}-byte upload limit.`);
  if (startsWith(bytes, CFB_MAGIC))
    return failure("UNSUPPORTED_ENCRYPTED_FILE", "Encrypted or password-protected Office files are not supported.");
  try {
    inspectPptxZip(bytes, zipLimits(value));
  } catch (error) {
    const code = typeof error === "object" && error !== null && "code" in error ? String(error.code) : "";
    if (code === "ZIP_ENCRYPTED")
      return failure("UNSUPPORTED_ENCRYPTED_FILE", "Encrypted or password-protected PPTX packages are not supported.");
    if (code === "ZIP_LIMIT_EXCEEDED")
      return failure("TEMPLATE_LIMIT_EXCEEDED", "Template package exceeds a ZIP safety limit.");
    return failure("MALFORMED_TEMPLATE", "Template package failed defensive ZIP validation.");
  }
  try {
    const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    const contentTypePart = zip.file("[Content_Types].xml");
    if (!contentTypePart) return failure("MALFORMED_TEMPLATE", "Template package has no content-type registry.");
    const contentTypes = await contentTypePart.async("string");
    xmlParser.parse(contentTypes);
    if (/macroEnabled|vbaProject|application\/vnd\.ms-powerpoint/iu.test(contentTypes)) {
      return failure(
        "UNSUPPORTED_MACRO_FILE",
        "Macro-enabled PowerPoint packages are not supported by the template bridge.",
      );
    }
    if (!/presentationml\.presentation\.main\+xml/iu.test(contentTypes)) {
      return failure("MALFORMED_TEMPLATE", "Uploaded package is not a standard .pptx presentation.");
    }
  } catch {
    return failure("MALFORMED_TEMPLATE", "Template package metadata could not be parsed safely.");
  }
  return undefined;
}

function sha256(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

function hash(bytes: Uint8Array): string {
  return `sha256:${sha256(bytes)}`;
}

function point(value: number): number {
  return Math.round((value / EMU_PER_POINT) * 100) / 100;
}

function bounds(
  value: Readonly<{ x: number; y: number; w: number; h: number }> | null,
  slideWidth: number,
  slideHeight: number,
): TemplateBounds {
  if (!value || value.w <= 0 || value.h <= 0)
    return Object.freeze({ x: 0, y: 0, width: slideWidth, height: slideHeight });
  return Object.freeze({ x: point(value.x), y: point(value.y), width: point(value.w), height: point(value.h) });
}

function placeholderCapabilities(
  type: string,
): Readonly<{ kinds: TemplatePlaceholderSpec["acceptedContentKinds"]; support: TemplatePlaceholderSpec["support"] }> {
  if (["title", "ctrTitle", "subTitle", "body", "obj", "text"].includes(type))
    return { kinds: Object.freeze(["text"]), support: "supported" };
  if (["pic", "image"].includes(type)) return { kinds: Object.freeze(["image"]), support: "supported" };
  if (["chart"].includes(type)) return { kinds: Object.freeze(["chart"]), support: "metadata-only" };
  if (["tbl", "table"].includes(type)) return { kinds: Object.freeze(["table"]), support: "metadata-only" };
  return { kinds: Object.freeze([]), support: "metadata-only" };
}

function characterBudget(box: TemplateBounds, type: string): number | undefined {
  if (!["title", "ctrTitle", "subTitle", "body", "obj", "text"].includes(type)) return undefined;
  const perLine = Math.max(8, Math.floor(box.width / (type.includes("title") || type === "ctrTitle" ? 14 : 8)));
  const lines = Math.max(1, Math.floor(box.height / (type.includes("title") || type === "ctrTitle" ? 30 : 20)));
  return Math.max(12, Math.min(10_000, perLine * lines));
}

function fontsOf(kit: OfficeKit, presentation: OfficePresentation): readonly TemplateFontSpec[] {
  const source = kit.getPresentationFonts(presentation);
  const embeddedCount = kit
    .listPackageParts(presentation)
    .filter((part) => /(?:^\/ppt\/fonts\/|fontdata|obfuscatedfont)/iu.test(`${part.name}:${part.contentType}`)).length;
  if (!source)
    return Object.freeze(
      Array.from({ length: embeddedCount }, (_item, index) =>
        Object.freeze({
          family: `Embedded font resource ${index + 1}`,
          roles: Object.freeze([]),
          embedded: true,
          redistributable: false as const,
        }),
      ),
    );
  const roles = new Map<string, Set<TemplateFontSpec["roles"][number]>>();
  const add = (family: string | null, ...items: TemplateFontSpec["roles"][number][]): void => {
    if (!family) return;
    const existing = roles.get(family) ?? new Set();
    items.forEach((role) => existing.add(role));
    roles.set(family, existing);
  };
  add(source.majorLatin, "major");
  add(source.minorLatin, "minor");
  add(source.majorEastAsian, "major", "east-asian");
  add(source.minorEastAsian, "minor", "east-asian");
  add(source.majorComplexScript, "major", "complex-script");
  add(source.minorComplexScript, "minor", "complex-script");
  const declared = [...roles.entries()]
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([family, value]) =>
      Object.freeze({
        family,
        roles: Object.freeze([...value].sort()),
        embedded: false,
        redistributable: false as const,
      }),
    );
  const embedded = Array.from({ length: embeddedCount }, (_item, index) =>
    Object.freeze({
      family: `Embedded font resource ${index + 1}`,
      roles: Object.freeze([]),
      embedded: true,
      redistributable: false as const,
    }),
  );
  return Object.freeze([...declared, ...embedded]);
}

function backgroundOf(value: import("@office-kit/pptx").SlideBackground): TemplateLayoutSpec["background"] {
  if (value.kind === "inherit") return Object.freeze({ kind: "none" });
  if (value.kind === "solid") {
    const color = value.color.startsWith("#") ? value.color : `#${value.color}`;
    return /^#[A-Fa-f0-9]{6}$/u.test(color)
      ? Object.freeze({ kind: "solid", color })
      : Object.freeze({ kind: "unknown" });
  }
  return Object.freeze({ kind: value.kind });
}

function extractSpec(
  kit: OfficeKit,
  presentation: OfficePresentation,
  bytes: Uint8Array,
  value: Required<TemplateBridgeLimits>,
): TemplateSpec | TemplateBridgeFailure {
  const size = kit.getSlideSize(presentation);
  if (!size || size.width <= 0 || size.height <= 0)
    return failure("MALFORMED_TEMPLATE", "Template slide size is missing or invalid.");
  const slideWidth = point(size.width);
  const slideHeight = point(size.height);
  const kitLayouts = kit.getSlideLayouts(presentation);
  if (kitLayouts.length === 0) return failure("MISSING_LAYOUT", "Template contains no slide layouts.");
  if (kitLayouts.length > value.maxLayouts)
    return failure("TEMPLATE_LIMIT_EXCEEDED", `Template contains more than ${value.maxLayouts} layouts.`);

  const masterParts = [...kit.getSlideMasterPartNames(presentation)].sort();
  const masterIdByPart = new Map(masterParts.map((part, index) => [part, `master-${index + 1}`]));
  const unknownMasterId = "master-unresolved";
  const masterLayouts = new Map<string, string[]>();
  for (const id of masterIdByPart.values()) masterLayouts.set(id, []);
  const diagnostics: TemplateDiagnostic[] = [
    {
      code: "UNKNOWN_CONTENT_PRESERVED",
      severity: "info",
      message: "Unsupported and unknown OOXML remains opaque and is preserved in exported copies.",
    },
  ];
  const placeholders: TemplatePlaceholderSpec[] = [];
  const layouts: TemplateLayoutSpec[] = [];

  kitLayouts.forEach((layout, layoutIndex) => {
    const layoutId = `layout-${layoutIndex + 1}`;
    const slideUsingLayout = kit.getSlidesByLayout(presentation, layout)[0];
    const masterPart = slideUsingLayout ? kit.getSlideMasterPartName(slideUsingLayout) : null;
    let masterId = masterPart ? masterIdByPart.get(masterPart) : undefined;
    if (!masterId && masterParts.length === 1) masterId = masterIdByPart.get(masterParts[0]!);
    if (!masterId) {
      masterId = unknownMasterId;
      if (!masterLayouts.has(masterId)) masterLayouts.set(masterId, []);
      diagnostics.push({
        code: "MISSING_LAYOUT",
        severity: "warning",
        message: `The master for unused layout ${kit.getSlideLayoutName(layout)} could not be resolved through public APIs.`,
        targetId: layoutId,
      });
    }
    masterLayouts.get(masterId)!.push(layoutId);
    const placeholderIds: string[] = [];
    kit.getSlideLayoutPlaceholders(layout).forEach((item, placeholderIndex) => {
      const id = `${layoutId}-placeholder-${placeholderIndex + 1}`;
      const type = item.type ?? "body";
      const frame = bounds(item.bounds, slideWidth, slideHeight);
      const capability = placeholderCapabilities(type);
      const budget = characterBudget(frame, type);
      placeholderIds.push(id);
      placeholders.push(
        Object.freeze({
          id,
          masterId,
          layoutId,
          name: item.name || `${type} ${placeholderIndex + 1}`,
          type,
          bounds: frame,
          acceptedContentKinds: capability.kinds,
          support: capability.support,
          required: false,
          ...(budget === undefined ? {} : { maxCharacters: budget }),
          sourceIndex: item.idx ?? 0,
        }),
      );
    });
    layouts.push(
      Object.freeze({
        id: layoutId,
        masterId,
        name: kit.getSlideLayoutName(layout) || `Layout ${layoutIndex + 1}`,
        type: kit.getSlideLayoutType(layout) ?? "custom",
        background: backgroundOf(kit.getSlideLayoutBackground(layout)),
        placeholderIds: Object.freeze(placeholderIds),
        support: placeholderIds.some((id) => placeholders.find((item) => item.id === id)?.support === "supported")
          ? "supported"
          : "metadata-only",
      }),
    );
  });
  if (placeholders.length > value.maxPlaceholders)
    return failure("TEMPLATE_LIMIT_EXCEEDED", `Template contains more than ${value.maxPlaceholders} placeholders.`);

  const masters: TemplateMasterSpec[] = [...masterLayouts.entries()].map(([id, layoutIds], index) =>
    Object.freeze({
      id,
      name: id === unknownMasterId ? "Unresolved master" : `Master ${index + 1}`,
      layoutIds: Object.freeze(layoutIds),
    }),
  );
  const theme = kit.getPresentationTheme(presentation);
  const core = kit.getCoreProperties(presentation);
  const spec: TemplateSpec = Object.freeze({
    schemaVersion: TEMPLATE_SPEC_SCHEMA_VERSION,
    format: TEMPLATE_SPEC_FORMAT,
    templateHash: hash(bytes),
    document: Object.freeze({
      ...(core?.title ? { title: core.title } : {}),
      ...(core?.creator ? { creator: core.creator } : {}),
      slideCount: kit.getSlides(presentation).length,
      sourceBytes: bytes.byteLength,
    }),
    slideSize: Object.freeze({ width: slideWidth, height: slideHeight }),
    theme: theme
      ? Object.freeze({
          name: theme.name,
          colors: Object.freeze(Object.fromEntries(Object.entries(theme).filter(([key]) => key !== "name"))),
        })
      : null,
    fonts: fontsOf(kit, presentation),
    masters: Object.freeze(masters),
    layouts: Object.freeze(layouts),
    placeholders: Object.freeze(placeholders),
    diagnostics: Object.freeze(diagnostics),
  });
  return isTemplateSpec(spec)
    ? spec
    : failure("MALFORMED_TEMPLATE", "Extracted template metadata did not satisfy TemplateSpec.");
}

function escapeXml(value: string): string {
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");
}

/** Schematic preview only: foreign XML, text, images, and scripts are never rendered. */
export function renderTemplateLayoutPreview(spec: TemplateSpec, layoutId = spec.layouts[0]?.id): string {
  const layout = spec.layouts.find((item) => item.id === layoutId);
  if (!layout)
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${spec.slideSize.width} ${spec.slideSize.height}" role="img" aria-label="Template layout unavailable"/>`;
  const frames = layout.placeholderIds
    .map((id) => spec.placeholders.find((item) => item.id === id))
    .filter((item): item is TemplatePlaceholderSpec => item !== undefined);
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${spec.slideSize.width} ${spec.slideSize.height}" role="img" aria-label="${escapeXml(layout.name)} template schematic"><rect width="100%" height="100%" fill="#f8fafc"/>${frames.map((item) => `<rect x="${item.bounds.x}" y="${item.bounds.y}" width="${item.bounds.width}" height="${item.bounds.height}" rx="4" fill="#e2e8f0" stroke="#64748b" stroke-dasharray="6 4"/><text x="${item.bounds.x + 8}" y="${item.bounds.y + 18}" font-family="sans-serif" font-size="12" fill="#334155">${escapeXml(item.name)} · ${escapeXml(item.type)}</text>`).join("")}</svg>`;
}

export async function inspectForeignPptxTemplate(
  bytes: Uint8Array,
  inputLimits: TemplateBridgeLimits = {},
): Promise<TemplateInspectionResult> {
  const value = limits(inputLimits);
  const invalid = await validatePackage(bytes, value);
  if (invalid) return invalid;
  const kit = await officeKit();
  if ("status" in kit) return kit;
  try {
    const presentation = await kit.loadPresentation(bytes);
    const issues = kit.validatePresentation(presentation);
    if (issues.some((issue) => issue.severity === "error"))
      return failure("MALFORMED_TEMPLATE", "Template violates required PresentationML package invariants.");
    const spec = extractSpec(kit, presentation, bytes, value);
    if ("status" in spec) return spec;
    return Object.freeze({
      status: "ok",
      spec,
      previewSvg: renderTemplateLayoutPreview(spec, spec.layouts.find((layout) => layout.support === "supported")?.id),
      adapter: Object.freeze({ package: "@office-kit/pptx" as const, version: OFFICE_KIT_VERSION }),
    });
  } catch {
    return failure("MALFORMED_TEMPLATE", "Template could not be inspected by the preservation adapter.");
  }
}

function decodeImageSource(source: string, maxBytes: number): Uint8Array | undefined {
  const match = /^data:image\/(png|jpeg);base64,([A-Za-z0-9+/]+={0,2})$/u.exec(source);
  if (!match) return undefined;
  const bytes = Buffer.from(match[2]!, "base64");
  return bytes.byteLength <= maxBytes ? bytes : undefined;
}

async function partHashes(bytes: Uint8Array): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
  const result = new Map<string, string>();
  for (const name of Object.keys(zip.files).sort()) {
    const item = zip.files[name];
    if (item?.dir) continue;
    result.set(name, sha256(await item!.async("uint8array")));
  }
  return result;
}

async function preservationReport(
  source: Uint8Array,
  output: Uint8Array,
): Promise<TemplatePreservationReport | TemplateBridgeFailure> {
  const before = await partHashes(source);
  const after = await partHashes(output);
  const changed: TemplatePartReportEntry[] = [];
  const added: TemplatePartReportEntry[] = [];
  const removed: TemplatePartReportEntry[] = [];
  const untouched: TemplatePartReportEntry[] = [];
  for (const [name, beforeSha256] of before) {
    const afterSha256 = after.get(name);
    if (!afterSha256) removed.push({ name, beforeSha256 });
    else if (beforeSha256 === afterSha256) untouched.push({ name, beforeSha256, afterSha256 });
    else changed.push({ name, beforeSha256, afterSha256 });
  }
  for (const [name, afterSha256] of after) if (!before.has(name)) added.push({ name, afterSha256 });
  const allowedChanged = new Set([
    "[Content_Types].xml",
    "ppt/presentation.xml",
    "ppt/_rels/presentation.xml.rels",
    "docProps/app.xml",
  ]);
  const unexpected = changed.filter((item) => !allowedChanged.has(item.name));
  if (removed.length > 0 || unexpected.length > 0) {
    return failure(
      "MALFORMED_TEMPLATE",
      "Template export changed or removed an unrelated source package part; the copy was refused.",
    );
  }
  return Object.freeze({
    sourceHash: hash(source),
    outputHash: hash(output),
    changed: Object.freeze(changed),
    added: Object.freeze(added),
    removed: Object.freeze(removed),
    untouched: Object.freeze(untouched),
  });
}

export async function exportTemplateCopy(
  sourceBytes: Uint8Array,
  template: TemplateSpec,
  binding: TemplateBindingSpec,
  document: DeckSpec,
  inputLimits: TemplateBridgeLimits = {},
): Promise<TemplateExportResult> {
  const value = limits(inputLimits);
  if (!isTemplateSpec(template) || !isTemplateBindingSpec(binding))
    return failure("MALFORMED_TEMPLATE", "Template or binding document is invalid.");
  if (binding.bindings.length > value.maxBindingEntries)
    return failure("TEMPLATE_LIMIT_EXCEEDED", `Binding contains more than ${value.maxBindingEntries} entries.`);
  if (hash(sourceBytes) !== template.templateHash)
    return failure("STALE_TEMPLATE", "Stored template bytes no longer match TemplateSpec.");
  const checked = validateTemplateBindings(template, binding, document);
  if (!checked.ok)
    return Object.freeze({
      status: "invalid",
      code: checked.diagnostics[0]?.code ?? "MALFORMED_TEMPLATE",
      message: checked.diagnostics[0]?.message ?? "Template binding is invalid.",
      diagnostics: checked.diagnostics,
    });
  const invalid = await validatePackage(sourceBytes, value);
  if (invalid) return invalid;
  const kit = await officeKit();
  if ("status" in kit) return kit;
  try {
    const presentation = await kit.loadPresentation(sourceBytes);
    const layoutIndex = template.layouts.findIndex((item) => item.id === binding.layoutId);
    const layout = kit.getSlideLayouts(presentation)[layoutIndex];
    if (!layout) return failure("MISSING_LAYOUT", "Selected layout no longer exists in the source template.");
    const slide = kit.addSlide(presentation, { layout });
    for (const entry of binding.bindings) {
      const placeholder = template.placeholders.find((item) => item.id === entry.placeholderId);
      if (!placeholder) return failure("MISSING_PLACEHOLDER", "Selected placeholder no longer exists in TemplateSpec.");
      const shape = kit.findSlidePlaceholderByIdx(slide, placeholder.sourceIndex);
      if (!shape)
        return failure("MISSING_PLACEHOLDER", `Placeholder ${placeholder.name} was not inherited by the new slide.`);
      if (entry.operation === "set-text") {
        const content = document.data[entry.nodeId];
        if (typeof content !== "string")
          return failure("INVALID_BINDING_KIND", `${entry.nodeId} does not contain text.`);
        kit.setShapeText(shape, content);
      } else {
        const asset = document.assets[entry.nodeId];
        const image = asset ? decodeImageSource(asset.src, value.maxImageBytes) : undefined;
        if (!image)
          return failure(
            "INVALID_BINDING_KIND",
            `${entry.nodeId} must be an embedded PNG or JPEG within the image limit.`,
          );
        // Newly inherited picture placeholders may be represented as a shape
        // with a picture fill rather than a `<p:pic>` until content is bound.
        kit.setShapeImageFill(shape, image);
      }
    }
    const issues = kit.validatePresentation(presentation);
    if (issues.some((issue) => issue.severity === "error"))
      return failure("MALFORMED_TEMPLATE", "Bound template violates required PresentationML invariants.");
    const output = await kit.savePresentation(presentation);
    const outputInvalid = await validatePackage(output, value);
    if (outputInvalid) return outputInvalid;
    const report = await preservationReport(sourceBytes, output);
    if ("status" in report) return report;
    return Object.freeze({
      status: "ok",
      bytes: output,
      report,
      diagnostics: Object.freeze([
        ...checked.diagnostics,
        {
          code: "UNKNOWN_CONTENT_PRESERVED" as const,
          severity: "info" as const,
          message: `${report.untouched.length} original package parts were preserved byte-for-byte.`,
        },
      ]),
    });
  } catch {
    return failure("MALFORMED_TEMPLATE", "Template export failed without modifying the original upload.");
  }
}

export function createTemplateBinding(
  template: TemplateSpec,
  document: DeckSpec,
  layoutId: string,
  bindings: TemplateBindingSpec["bindings"],
): TemplateBindingSpec {
  return Object.freeze({
    schemaVersion: TEMPLATE_BINDING_SCHEMA_VERSION,
    format: TEMPLATE_BINDING_FORMAT,
    templateHash: template.templateHash,
    sourceRevision: document.provenance.revision,
    layoutId,
    bindings: Object.freeze(bindings.map((entry) => Object.freeze({ ...entry }))),
  });
}
