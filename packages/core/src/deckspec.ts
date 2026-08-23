import { PPTX_UI_ELEMENT, type PrimitiveType, type RawChild, type RawElement } from "./types.js";
import { computeDeckRevision } from "./revision.js";
import { AuthoringError, pascalType } from "./diagnostics.js";

export const DECK_SPEC_SCHEMA_VERSION = 1 as const;
export const DECK_SPEC_FORMAT = "pptx-ui-deckspec/v1" as const;

export interface DeckSpecAsset {
  readonly src: string;
  readonly alt?: string;
  readonly fit?: string;
  readonly exportAs?: string;
}

export interface DeckSpecNode {
  readonly id: string;
  readonly type: PrimitiveType;
  readonly key?: string;
  readonly props: Readonly<Record<string, unknown>>;
  readonly childIds: readonly string[];
}

export interface DeckSpecStructure {
  readonly rootId: string;
  readonly nodes: Readonly<Record<string, DeckSpecNode>>;
}

export interface DeckSpecProvenance {
  readonly revision: string;
  readonly source?: string;
}

/**
 * JSON-safe presentation document. Structure is a flat adjacency list;
 * text lives in `data`, image payloads in `assets`, and revision metadata
 * in `provenance`. No React/JSX symbols.
 */
export interface DeckSpec {
  readonly schemaVersion: typeof DECK_SPEC_SCHEMA_VERSION;
  readonly format: typeof DECK_SPEC_FORMAT;
  readonly structure: DeckSpecStructure;
  readonly data: Readonly<Record<string, unknown>>;
  readonly assets: Readonly<Record<string, DeckSpecAsset>>;
  readonly provenance: DeckSpecProvenance;
}

const primitiveTypes = new Set<PrimitiveType>([
  "deck",
  "slide",
  "theme",
  "box",
  "text",
  "shape",
  "line",
  "image",
  "notes",
  "table",
  "chart",
]);

function isRawElement(value: unknown): value is RawElement {
  return typeof value === "object"
    && value !== null
    && !Array.isArray(value)
    && (value as RawElement).$$typeof === PPTX_UI_ELEMENT;
}

function flattenChildren(children: readonly RawChild[]): RawChild[] {
  const result: RawChild[] = [];
  for (const child of children) {
    if (Array.isArray(child)) result.push(...flattenChildren(child));
    else if (child !== null && child !== undefined && child !== false && child !== true) result.push(child);
  }
  return result;
}

function explicitId(element: RawElement): string | undefined {
  const value = (element.props as { id?: unknown }).id;
  return typeof value === "string" && value.length > 0 ? value : undefined;
}

function createIdFactory(): (prefix: string, explicit?: string) => string {
  const counters = new Map<string, number>();
  const used = new Set<string>();
  return (prefix, explicit) => {
    if (explicit) {
      if (used.has(explicit)) throw new Error(`Duplicate element id: ${explicit}`);
      used.add(explicit);
      return explicit;
    }
    let next = (counters.get(prefix) ?? 0) + 1;
    let id = `${prefix}-${next}`;
    while (used.has(id)) {
      next += 1;
      id = `${prefix}-${next}`;
    }
    counters.set(prefix, next);
    used.add(id);
    return id;
  };
}

function collectText(children: readonly RawChild[], element: RawElement, id: string): string {
  return flattenChildren(children)
    .map((child) => {
      if (typeof child === "string" || typeof child === "number") return String(child);
      throw new AuthoringError("Text elements may only contain strings or numbers.", {
        element: pascalType(element.type),
        id,
        ...(element.source === undefined ? {} : { source: element.source }),
      });
    })
    .join("");
}

function cloneWithId(element: RawElement, id: string): RawElement {
  const props = Object.freeze({ ...(element.props as Record<string, unknown>), id });
  return Object.freeze({
    $$typeof: PPTX_UI_ELEMENT,
    type: element.type,
    props,
    children: element.children,
    ...(element.key === undefined ? {} : { key: element.key }),
  });
}

function stripAuthoringKeys(props: Readonly<Record<string, unknown>>): Record<string, unknown> {
  const next: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(props)) {
    if (key === "children" || key === "src") continue;
    next[key] = value;
  }
  return next;
}

/**
 * Flattens a semantic tree into a JSON-safe DeckSpec. Text is stored under
 * `data[id]`, images under `assets[id]`, and every node gets a stable id.
 */
export function toDeckSpec(root: RawElement, options: { source?: string } = {}): DeckSpec {
  if (!isRawElement(root)) throw new Error("toDeckSpec requires a PPTX UI <Deck> element.");
  if (root.type !== "deck") throw new Error("DeckSpec root must be a <Deck>.");

  const nextId = createIdFactory();
  const nodes: Record<string, DeckSpecNode> = {};
  const data: Record<string, unknown> = {};
  const assets: Record<string, DeckSpecAsset> = {};

  function visit(element: RawElement): string {
    const id = nextId(element.type, explicitId(element));
    const identified = explicitId(element) === id ? element : cloneWithId(element, id);
    const childIds: string[] = [];

    if (identified.type === "text" || identified.type === "notes") {
      const text = collectText(identified.children, element, id);
      if (text.length > 0) data[id] = text;
    } else {
      for (const child of flattenChildren(identified.children)) {
        if (isRawElement(child)) childIds.push(visit(child));
        else if (typeof child === "string" || typeof child === "number") {
          const textId = nextId("text");
          data[textId] = String(child);
          nodes[textId] = Object.freeze({
            id: textId,
            type: "text",
            props: Object.freeze({ id: textId }),
            childIds: Object.freeze([]),
          });
          childIds.push(textId);
        }
      }
    }

    if (identified.type === "image") {
      const image = identified.props as { src?: unknown; alt?: unknown; fit?: unknown; exportAs?: unknown };
      if (typeof image.src === "string") {
        assets[id] = Object.freeze({
          src: image.src,
          ...(typeof image.alt === "string" ? { alt: image.alt } : {}),
          ...(typeof image.fit === "string" ? { fit: image.fit } : {}),
          ...(typeof image.exportAs === "string" ? { exportAs: image.exportAs } : {}),
        });
      }
    }

    nodes[id] = Object.freeze({
      id,
      type: identified.type,
      props: Object.freeze(stripAuthoringKeys(identified.props as Record<string, unknown>)),
      childIds: Object.freeze(childIds),
      ...(identified.key === undefined ? {} : { key: identified.key }),
    });
    return id;
  }

  const rootId = visit(root);
  const spec: DeckSpec = Object.freeze({
    schemaVersion: DECK_SPEC_SCHEMA_VERSION,
    format: DECK_SPEC_FORMAT,
    structure: Object.freeze({
      rootId,
      nodes: Object.freeze(nodes),
    }),
    data: Object.freeze(data),
    assets: Object.freeze(assets),
    provenance: Object.freeze({
      revision: "",
      ...(options.source === undefined ? {} : { source: options.source }),
    }),
  });

  const reconstructed = materializeDeckSpec(spec);
  return Object.freeze({
    ...spec,
    provenance: Object.freeze({
      revision: computeDeckRevision(reconstructed),
      ...(options.source === undefined ? {} : { source: options.source }),
    }),
  });
}

function materializeDeckSpec(spec: DeckSpec): RawElement {
  const { nodes } = spec.structure;
  const visiting = new Set<string>();

  function materialize(id: string): RawElement {
    if (visiting.has(id)) throw new Error(`DeckSpec contains a cycle at ${id}.`);
    const node = nodes[id];
    if (!node) throw new Error(`DeckSpec is missing node ${id}.`);
    visiting.add(id);

    const props: Record<string, unknown> = { ...node.props, id: node.id };
    const asset = spec.assets[id];
    if (asset) {
      props.src = asset.src;
      if (asset.alt !== undefined) props.alt = asset.alt;
      if (asset.fit !== undefined) props.fit = asset.fit;
      if (asset.exportAs !== undefined) props.exportAs = asset.exportAs;
    }

    const children: RawChild[] = [];
    const bound = spec.data[id];
    if (typeof bound === "string" && (node.type === "text" || node.type === "notes")) {
      children.push(bound);
    }
    for (const childId of node.childIds) children.push(materialize(childId));

    visiting.delete(id);
    return Object.freeze({
      $$typeof: PPTX_UI_ELEMENT,
      type: node.type,
      props: Object.freeze(props),
      children: Object.freeze(children),
      ...(node.key === undefined ? {} : { key: node.key }),
    });
  }

  const root = materialize(spec.structure.rootId);
  if (root.type !== "deck") throw new Error("DeckSpec root must be a <Deck>.");
  return root;
}

export function fromDeckSpec(spec: DeckSpec): RawElement {
  if (!isDeckSpec(spec)) throw new Error("Invalid DeckSpec document.");
  const root = materializeDeckSpec(spec);
  const revision = computeDeckRevision(root);
  if (spec.provenance.revision && spec.provenance.revision !== revision) {
    throw new Error(
      `DeckSpec revision mismatch: document has ${spec.provenance.revision}, reconstructed tree is ${revision}.`,
    );
  }
  return root;
}

export function isDeckSpec(value: unknown): value is DeckSpec {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  const candidate = value as Partial<DeckSpec>;
  if (candidate.schemaVersion !== DECK_SPEC_SCHEMA_VERSION) return false;
  if (candidate.format !== DECK_SPEC_FORMAT) return false;
  if (typeof candidate.structure !== "object" || candidate.structure === null) return false;
  if (typeof candidate.structure.rootId !== "string") return false;
  if (typeof candidate.structure.nodes !== "object" || candidate.structure.nodes === null) return false;
  if (typeof candidate.data !== "object" || candidate.data === null) return false;
  if (typeof candidate.assets !== "object" || candidate.assets === null) return false;
  if (typeof candidate.provenance !== "object" || candidate.provenance === null) return false;
  if (typeof candidate.provenance.revision !== "string") return false;
  const root = candidate.structure.nodes[candidate.structure.rootId];
  return !!root && primitiveTypes.has(root.type) && root.type === "deck";
}

export type CompileInput = RawElement | DeckSpec;

export function toRawElement(input: CompileInput): RawElement {
  return isDeckSpec(input) ? fromDeckSpec(input) : input;
}
