import {
  PPTX_UI_ELEMENT,
  TEXT_BEARING_TYPES,
  isPrimitiveType,
  type PrimitiveType,
  type RawChild,
  type RawElement,
} from "./types.js";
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

function isRawElement(value: unknown): value is RawElement {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as RawElement).$$typeof === PPTX_UI_ELEMENT
  );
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
      throw new AuthoringError(
        element.type === "notes"
          ? "Notes may only contain strings or numbers."
          : "Text elements may only contain strings, numbers and <Span> runs.",
        {
          element: pascalType(element.type),
          id,
          ...(element.source === undefined ? {} : { source: element.source }),
        },
      );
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
 * Marker wrapping a semantic element serialized inside another node's props
 * (`DeckProps.masters[].children`, `SlideProps.placeholderContent`). The live
 * form carries the `PPTX_UI_ELEMENT` symbol, which is not JSON-safe; the stanza
 * form is, so DeckSpec documents survive JSON transport losslessly.
 */
export const ENCODED_ELEMENT_KEY = "$$pptx-ui-element";

function isEncodedElement(value: unknown): value is {
  readonly type: PrimitiveType;
  readonly props: unknown;
  readonly children: unknown;
  readonly key?: string;
} {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as Record<string, unknown>)[ENCODED_ELEMENT_KEY] === true
  );
}

export function encodePropValue(value: unknown, seen: Set<object> = new Set()): unknown {
  if (isRawElement(value)) {
    if (seen.has(value)) throw new Error("Prop value contains a cycle.");
    seen.add(value);
    try {
      return Object.freeze({
        [ENCODED_ELEMENT_KEY]: true,
        type: value.type,
        ...(value.key === undefined ? {} : { key: value.key }),
        // Nested semantic elements (masters and placeholder content) are not
        // visited as top-level graph nodes, so their image sources must remain
        // embedded in the JSON-safe stanza. Top-level image sources are removed
        // by the caller and stored in `assets` instead.
        props: encodePropValue(value.props as Record<string, unknown>, seen),
        children: Object.freeze(flattenChildren(value.children).map((child) => encodePropValue(child, seen))),
      });
    } finally {
      seen.delete(value);
    }
  }
  if (Array.isArray(value)) {
    if (seen.has(value)) throw new Error("Prop value contains a cycle.");
    seen.add(value);
    try {
      return Object.freeze(value.map((entry) => encodePropValue(entry, seen)));
    } finally {
      seen.delete(value);
    }
  }
  if (typeof value === "object" && value !== null) {
    if (seen.has(value)) throw new Error("Prop value contains a cycle.");
    seen.add(value);
    try {
      return Object.freeze(
        Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, encodePropValue(entry, seen)])),
      );
    } finally {
      seen.delete(value);
    }
  }
  return value;
}

export function decodePropValue(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(decodePropValue);
  if (isEncodedElement(value)) {
    return {
      $$typeof: PPTX_UI_ELEMENT,
      type: value.type,
      ...(value.key === undefined ? {} : { key: value.key }),
      props: decodePropValue(value.props) as Record<string, unknown>,
      children: decodePropValue(value.children) as readonly RawChild[],
    } as unknown as RawElement;
  }
  if (typeof value === "object" && value !== null) {
    return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, decodePropValue(entry)]));
  }
  return value;
}

/**
 * Flattens a semantic tree into a JSON-safe DeckSpec. Text is stored under
 * `data[id]`, images under `assets[id]`, and every node gets a stable id.
 */
export function toDeckSpec(root: RawElement, options: { source?: string } = {}): DeckSpec {
  if (!isRawElement(root)) throw new Error("toDeckSpec requires a PPTX UI <Deck> element.");
  if (root.type !== "deck") throw new Error("DeckSpec root must be a <Deck>.");

  const nextId = createIdFactory();
  const nodes: Record<string, DeckSpecNode> = Object.create(null);
  const data: Record<string, unknown> = Object.create(null);
  const assets: Record<string, DeckSpecAsset> = Object.create(null);

  function visit(element: RawElement): string {
    const id = nextId(element.type, explicitId(element));
    const identified = explicitId(element) === id ? element : cloneWithId(element, id);
    const childIds: string[] = [];

    const inline = TEXT_BEARING_TYPES.has(identified.type) && identified.type !== "notes";
    const elements = flattenChildren(identified.children).filter((child) => isRawElement(child));
    const hasElements = elements.length > 0 && elements.every((child) => child.type === "span");
    if (TEXT_BEARING_TYPES.has(identified.type) && !(inline && hasElements)) {
      const text = collectText(identified.children, element, id);
      if (text.length > 0) data[id] = text;
    } else if (inline) {
      // Mixed inline content: every string becomes an unstyled <Span> so runs stay
      // in order and each one is addressable by id.
      for (const child of flattenChildren(identified.children)) {
        if (isRawElement(child)) childIds.push(visit(child));
        else if (typeof child === "string" || typeof child === "number") {
          if (String(child).length === 0) continue;
          const spanId = nextId("span");
          data[spanId] = String(child);
          nodes[spanId] = Object.freeze({
            id: spanId,
            type: "span",
            props: Object.freeze({ id: spanId }),
            childIds: Object.freeze([]),
          });
          childIds.push(spanId);
        }
      }
    } else {
      for (const child of flattenChildren(identified.children)) {
        if (isRawElement(child)) childIds.push(visit(child));
        else if ((typeof child === "string" && child.trim()) || typeof child === "number") {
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
      props: Object.freeze(
        encodePropValue(stripAuthoringKeys(identified.props as Record<string, unknown>)) as Record<string, unknown>,
      ),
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
      nodes: Object.freeze({ ...nodes }),
    }),
    data: Object.freeze({ ...data }),
    assets: Object.freeze({ ...assets }),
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
    const node = nodes[id];
    if (!node) throw new Error(`DeckSpec is missing node ${id}.`);
    if (visiting.has(id)) throw new Error(`DeckSpec contains a cycle at node ${id}.`);
    visiting.add(id);

    const mutableProps = decodePropValue({ ...node.props, id: node.id }) as Record<string, unknown>;
    const asset = Object.hasOwn(spec.assets, id) ? spec.assets[id] : undefined;
    if (asset) {
      mutableProps.src = asset.src;
      if (asset.alt !== undefined) mutableProps.alt = asset.alt;
      if (asset.fit !== undefined) mutableProps.fit = asset.fit;
      if (asset.exportAs !== undefined) mutableProps.exportAs = asset.exportAs;
    }

    const children: RawChild[] = [];
    const bound = spec.data[id];
    if (typeof bound === "string" && TEXT_BEARING_TYPES.has(node.type)) {
      children.push(bound);
    }
    for (const childId of node.childIds) children.push(materialize(childId));

    visiting.delete(id);
    return Object.freeze({
      $$typeof: PPTX_UI_ELEMENT,
      type: node.type,
      props: Object.freeze(mutableProps),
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
  if (
    typeof candidate.structure.nodes !== "object" ||
    candidate.structure.nodes === null ||
    Array.isArray(candidate.structure.nodes)
  )
    return false;
  if (typeof candidate.data !== "object" || candidate.data === null || Array.isArray(candidate.data)) return false;
  if (typeof candidate.assets !== "object" || candidate.assets === null || Array.isArray(candidate.assets))
    return false;
  if (typeof candidate.provenance !== "object" || candidate.provenance === null) return false;
  if (typeof candidate.provenance.revision !== "string") return false;
  if (typeof candidate.provenance.source !== "undefined" && typeof candidate.provenance.source !== "string")
    return false;

  const nodes = candidate.structure.nodes as Record<string, unknown>;
  const nodeIds = new Set(Object.keys(nodes));
  if (!nodeIds.has(candidate.structure.rootId)) return false;
  for (const [id, value] of Object.entries(nodes)) {
    if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
    const node = value as Partial<DeckSpecNode>;
    if (node.id !== id || typeof node.id !== "string" || node.id.length === 0) return false;
    if (typeof node.type !== "string" || !isPrimitiveType(node.type)) return false;
    if (typeof node.props !== "object" || node.props === null || Array.isArray(node.props)) return false;
    if (
      !Array.isArray(node.childIds) ||
      node.childIds.some((childId) => typeof childId !== "string" || childId.length === 0 || !nodeIds.has(childId))
    )
      return false;
    if (new Set(node.childIds).size !== node.childIds.length) return false;
    if (node.key !== undefined && typeof node.key !== "string") return false;
  }
  const root = nodes[candidate.structure.rootId] as DeckSpecNode;
  if (root.type !== "deck") return false;

  // Validate the graph as a strict rooted tree. A dangling, orphaned, or
  // cyclic node would otherwise fail much later during layout/materialization.
  const visited = new Set<string>();
  const pending = [candidate.structure.rootId];
  while (pending.length > 0) {
    const id = pending.pop()!;
    if (visited.has(id)) return false;
    visited.add(id);
    const node = nodes[id] as DeckSpecNode;
    for (const childId of node.childIds) pending.push(childId);
  }
  if (visited.size !== nodeIds.size) return false;

  const data = candidate.data as Record<string, unknown>;
  for (const id of Object.keys(data)) {
    const node = nodes[id] as DeckSpecNode | undefined;
    if (!node || !TEXT_BEARING_TYPES.has(node.type) || typeof data[id] !== "string") return false;
  }
  const assets = candidate.assets as Record<string, unknown>;
  for (const [id, value] of Object.entries(assets)) {
    const node = nodes[id] as DeckSpecNode | undefined;
    if (!node || node.type !== "image" || typeof value !== "object" || value === null || Array.isArray(value))
      return false;
    const asset = value as Partial<DeckSpecAsset>;
    if (typeof asset.src !== "string" || asset.src.length === 0) return false;
    for (const key of ["alt", "fit", "exportAs"] as const) {
      if (asset[key] !== undefined && typeof asset[key] !== "string") return false;
    }
  }
  return true;
}

export type CompileInput = RawElement | DeckSpec;

export function toRawElement(input: CompileInput): RawElement {
  return isDeckSpec(input) ? fromDeckSpec(input) : input;
}
