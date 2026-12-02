import { toDeckSpec, type DeckSpec } from "./deckspec.js";
import { PPTX_UI_ELEMENT, type RawChild, type RawElement, type SourceLocation } from "./types.js";

export const SOURCE_MAP_SCHEMA_VERSION = 1 as const;
export const SOURCE_MAP_FORMAT = "pptx-ui-source-map/v1" as const;

export type AuthoredConstructKind = "primitive" | "component-invocation" | "registry-pattern";

export interface SourceMapLocation {
  readonly file: string;
  readonly startLine: number;
  readonly startColumn: number;
  readonly endLine?: number;
  readonly endColumn?: number;
  readonly kind: AuthoredConstructKind;
  readonly fileHash: string;
  readonly component?: string;
}

export interface SourceMapEntry {
  /** Location of the expanded primitive itself, when the runtime exposes it. */
  readonly authored?: SourceMapLocation;
  /** Location of the component call that produced the primitive, when applicable. */
  readonly invocation?: SourceMapLocation;
}

/** Portable sidecar. It is intentionally not a DeckSpec field or revision input. */
export interface SourceMapSpec {
  readonly schemaVersion: typeof SOURCE_MAP_SCHEMA_VERSION;
  readonly format: typeof SOURCE_MAP_FORMAT;
  readonly deckRevision: string;
  readonly sources: Readonly<Record<string, SourceMapEntry>>;
}

export interface CreateSourceMapOptions {
  /** Required only when authored metadata contains absolute paths. */
  readonly projectRoot?: string;
  /** SHA-256 values keyed by either the authored path or its normalized relative path. */
  readonly fileHashes?: Readonly<Record<string, string>>;
}

export interface SourceMappedDeckSpec {
  readonly document: DeckSpec;
  readonly sourceMap: SourceMapSpec;
}

function isRawElement(value: unknown): value is RawElement {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as RawElement).$$typeof === PPTX_UI_ELEMENT
  );
}

function flatten(children: readonly RawChild[]): RawChild[] {
  const result: RawChild[] = [];
  for (const child of children) {
    if (Array.isArray(child)) result.push(...flatten(child));
    else if (child !== null && child !== undefined && child !== false && child !== true) result.push(child);
  }
  return result;
}

function normalizeSlashes(value: string): string {
  return value.replace(/\\/gu, "/");
}

function isAbsolutePortable(value: string): boolean {
  return value.startsWith("/") || /^[A-Za-z]:\//u.test(value) || value.startsWith("//");
}

function collapseRelative(value: string): string {
  const parts: string[] = [];
  for (const part of normalizeSlashes(value).split("/")) {
    if (part === "" || part === ".") continue;
    if (part === "..") {
      if (parts.length === 0) throw new Error(`Source path escapes the project root: ${value}`);
      parts.pop();
    } else {
      parts.push(part);
    }
  }
  if (parts.length === 0) throw new Error("Source path must name a project-relative file.");
  return parts.join("/");
}

function portablePath(file: string, projectRoot?: string): string {
  const normalizedFile = normalizeSlashes(file);
  if (
    normalizedFile.includes("\0") ||
    (/^[A-Za-z][A-Za-z0-9+.-]*:/u.test(normalizedFile) && !/^[A-Za-z]:\//u.test(normalizedFile))
  ) {
    throw new Error(`Source path must be a project-relative file, not a URI: ${file}`);
  }
  if (!isAbsolutePortable(normalizedFile)) return collapseRelative(normalizedFile);
  if (!projectRoot) throw new Error(`Absolute source path requires projectRoot and cannot be stored portably: ${file}`);
  const root = normalizeSlashes(projectRoot).replace(/\/+$/u, "");
  if (!isAbsolutePortable(root)) throw new Error("projectRoot must be absolute when converting absolute source paths.");
  const rootPrefix = `${root}/`;
  if (!normalizedFile.startsWith(rootPrefix)) throw new Error(`Source path is outside projectRoot: ${file}`);
  return collapseRelative(normalizedFile.slice(rootPrefix.length));
}

function validHash(value: string): boolean {
  return /^[a-f0-9]{64}$/u.test(value);
}

function positiveInteger(value: unknown): value is number {
  return typeof value === "number" && Number.isSafeInteger(value) && value > 0;
}

function locationFrom(
  source: SourceLocation,
  kind: AuthoredConstructKind,
  options: CreateSourceMapOptions,
  component?: string,
): SourceMapLocation {
  if (!source.file) throw new Error("Mapped source location is missing a file.");
  if (!positiveInteger(source.line) || !positiveInteger(source.column)) {
    throw new Error(`Mapped source location must have positive line and column: ${source.file}`);
  }
  const file = portablePath(source.file, options.projectRoot);
  const hash =
    source.fileHash ??
    options.fileHashes?.[source.file] ??
    options.fileHashes?.[normalizeSlashes(source.file)] ??
    options.fileHashes?.[file];
  if (!hash || !validHash(hash)) throw new Error(`Mapped source file requires a lowercase SHA-256: ${file}`);
  if ((source.endLine === undefined) !== (source.endColumn === undefined)) {
    throw new Error(`Mapped source end line and column must be provided together: ${file}`);
  }
  if (source.endLine !== undefined && (!positiveInteger(source.endLine) || !positiveInteger(source.endColumn))) {
    throw new Error(`Mapped source end position must be positive: ${file}`);
  }
  return Object.freeze({
    file,
    startLine: source.line,
    startColumn: source.column,
    ...(source.endLine === undefined ? {} : { endLine: source.endLine, endColumn: source.endColumn }),
    kind,
    fileHash: hash,
    ...(component === undefined ? {} : { component }),
  });
}

function explicitId(element: RawElement): string | undefined {
  const id = (element.props as { id?: unknown }).id;
  return typeof id === "string" && id.length > 0 ? id : undefined;
}

/**
 * Builds a portable source-map sidecar from explicit semantic IDs only.
 * Generated IDs are deliberately ineligible for write-back.
 */
export function createSourceMapSpec(
  root: RawElement,
  deckRevision: string,
  options: CreateSourceMapOptions = {},
): SourceMapSpec {
  const sources: Record<string, SourceMapEntry> = {};
  const seenIds = new Set<string>();

  function visit(element: RawElement): void {
    const id = explicitId(element);
    if (id) {
      if (seenIds.has(id)) throw new Error(`Duplicate source-map node id: ${id}`);
      seenIds.add(id);
      const authored = element.source === undefined ? undefined : locationFrom(element.source, "primitive", options);
      const invocation =
        element.invocation === undefined
          ? undefined
          : locationFrom(element.invocation.source, "component-invocation", options, element.invocation.component);
      if (authored !== undefined || invocation !== undefined) {
        sources[id] = Object.freeze({
          ...(authored === undefined ? {} : { authored }),
          ...(invocation === undefined ? {} : { invocation }),
        });
      }
    }
    for (const child of flatten(element.children)) if (isRawElement(child)) visit(child);
  }

  visit(root);
  const sourceMap: SourceMapSpec = Object.freeze({
    schemaVersion: SOURCE_MAP_SCHEMA_VERSION,
    format: SOURCE_MAP_FORMAT,
    deckRevision,
    sources: Object.freeze(sources),
  });
  validateSourceMapSpec(sourceMap);
  return sourceMap;
}

/** Emits DeckSpec and its non-semantic source map without changing DeckSpec v1. */
export function toDeckSpecWithSourceMap(
  root: RawElement,
  options: CreateSourceMapOptions & { source?: string } = {},
): SourceMappedDeckSpec {
  const document = toDeckSpec(root, options.source === undefined ? {} : { source: options.source });
  return Object.freeze({
    document,
    sourceMap: createSourceMapSpec(root, document.provenance.revision, options),
  });
}

function isLocation(value: unknown): value is SourceMapLocation {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  const location = value as Partial<SourceMapLocation>;
  return (
    typeof location.file === "string" &&
    !location.file.includes("\0") &&
    !/^[A-Za-z][A-Za-z0-9+.-]*:/u.test(location.file) &&
    !isAbsolutePortable(normalizeSlashes(location.file)) &&
    (() => {
      try {
        return collapseRelative(location.file) === normalizeSlashes(location.file);
      } catch {
        return false;
      }
    })() &&
    positiveInteger(location.startLine) &&
    positiveInteger(location.startColumn) &&
    ((location.endLine === undefined && location.endColumn === undefined) ||
      (positiveInteger(location.endLine) && positiveInteger(location.endColumn))) &&
    (location.kind === "primitive" ||
      location.kind === "component-invocation" ||
      location.kind === "registry-pattern") &&
    typeof location.fileHash === "string" &&
    validHash(location.fileHash) &&
    (location.component === undefined || typeof location.component === "string")
  );
}

export function isSourceMapSpec(value: unknown): value is SourceMapSpec {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  const spec = value as Partial<SourceMapSpec>;
  if (spec.schemaVersion !== SOURCE_MAP_SCHEMA_VERSION || spec.format !== SOURCE_MAP_FORMAT) return false;
  if (typeof spec.deckRevision !== "string" || spec.deckRevision.length === 0) return false;
  if (typeof spec.sources !== "object" || spec.sources === null || Array.isArray(spec.sources)) return false;
  return Object.entries(spec.sources).every(([id, entry]) => {
    if (id.length === 0 || typeof entry !== "object" || entry === null || Array.isArray(entry)) return false;
    const candidate = entry as SourceMapEntry;
    if (candidate.authored === undefined && candidate.invocation === undefined) return false;
    return (
      (candidate.authored === undefined || isLocation(candidate.authored)) &&
      (candidate.invocation === undefined || isLocation(candidate.invocation))
    );
  });
}

/** Validates schema plus optional DeckSpec node/revision referential integrity. */
export function validateSourceMapSpec(value: unknown, document?: DeckSpec): asserts value is SourceMapSpec {
  if (!isSourceMapSpec(value)) throw new Error("Invalid SourceMapSpec sidecar.");
  if (!document) return;
  if (value.deckRevision !== document.provenance.revision) {
    throw new Error("SourceMapSpec deckRevision does not match DeckSpec provenance.revision.");
  }
  for (const id of Object.keys(value.sources)) {
    if (!document.structure.nodes[id]) throw new Error(`SourceMapSpec references missing DeckSpec node: ${id}`);
  }
}
