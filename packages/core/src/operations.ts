import { decodePropValue, encodePropValue, fromDeckSpec, isDeckSpec, toDeckSpec } from "./deckspec.js";
import { computeDeckRevision } from "./revision.js";
import { pascalType } from "./diagnostics.js";
import {
  PPTX_UI_ELEMENT,
  isPrimitiveType,
  type PrimitiveType,
  type RawChild,
  type RawElement,
  type SourceInvocation,
  type SourceLocation,
} from "./types.js";

export { computeDeckRevision } from "./revision.js";

export const DECK_PATCH_SCHEMA_VERSION = 1 as const;

export type SerializedRawChild =
  | SerializedRawElement
  | string
  | number
  | boolean
  | null
  | readonly SerializedRawChild[];

/** JSON-safe semantic node used by cross-process agent patches. */
export interface SerializedRawElement {
  readonly type: PrimitiveType;
  readonly key?: string;
  readonly props: Readonly<Record<string, unknown>>;
  readonly children: readonly SerializedRawChild[];
  readonly source?: SourceLocation;
  readonly invocation?: SourceInvocation;
}

/** Programmatic patches may pass JSX nodes directly; serialized patches use the JSON-safe form. */
export type PatchNode = RawElement | SerializedRawElement;

export interface SetTextOperation {
  readonly type: "set-text";
  readonly targetId: string;
  readonly text: string;
}

export interface SetPropsOperation {
  readonly type: "set-props";
  readonly targetId: string;
  readonly props?: Readonly<Record<string, unknown>>;
  readonly unset?: readonly string[];
}

export interface ReplaceNodeOperation {
  readonly type: "replace-node";
  readonly targetId: string;
  readonly node: PatchNode;
}

export interface RemoveNodeOperation {
  readonly type: "remove-node";
  readonly targetId: string;
}

export interface InsertChildOperation {
  readonly type: "insert-child";
  readonly parentId: string;
  readonly node: PatchNode;
  readonly index?: number;
}

export type DeckOperation =
  | SetTextOperation
  | SetPropsOperation
  | ReplaceNodeOperation
  | RemoveNodeOperation
  | InsertChildOperation;

export interface DeckPatch {
  readonly schemaVersion: typeof DECK_PATCH_SCHEMA_VERSION;
  readonly id: string;
  readonly baseRevision?: string;
  readonly actor?: string;
  readonly reason?: string;
  readonly operations: readonly DeckOperation[];
}

export interface PatchAuditEntry {
  readonly operationIndex: number;
  readonly operationType: DeckOperation["type"];
  readonly targetId: string;
  readonly summary: string;
}

export interface AppliedDeckPatch {
  readonly root: RawElement;
  readonly document: import("./deckspec.js").DeckSpec;
  readonly previousRevision: string;
  readonly revision: string;
  readonly inverse: DeckPatch;
  readonly audit: readonly PatchAuditEntry[];
}

export interface ApplyDeckPatchOptions {
  /**
   * Defaults to true. Set to false only for explicit conflict-resolution tools.
   */
  readonly enforceBaseRevision?: boolean;
}

function isRawElement(value: unknown): value is RawElement {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as RawElement).$$typeof === PPTX_UI_ELEMENT
  );
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function isSourceLocation(value: unknown): value is SourceLocation | undefined {
  if (value === undefined) return true;
  if (!isPlainObject(value)) return false;
  return (
    (value.file === undefined || typeof value.file === "string") &&
    (value.line === undefined || typeof value.line === "number") &&
    (value.column === undefined || typeof value.column === "number") &&
    (value.endLine === undefined || typeof value.endLine === "number") &&
    (value.endColumn === undefined || typeof value.endColumn === "number") &&
    (value.fileHash === undefined || typeof value.fileHash === "string")
  );
}

function isSourceInvocation(value: unknown): value is SourceInvocation | undefined {
  if (value === undefined) return true;
  return (
    isPlainObject(value) &&
    typeof value.component === "string" &&
    value.source !== undefined &&
    isSourceLocation(value.source)
  );
}

function isSerializedRawElement(value: unknown): value is SerializedRawElement {
  if (!isPlainObject(value)) return false;
  return (
    isPrimitiveType(value.type) &&
    isPlainObject(value.props) &&
    Array.isArray(value.children) &&
    (value.key === undefined || typeof value.key === "string") &&
    isSourceLocation(value.source) &&
    isSourceInvocation(value.invocation)
  );
}

function jsonSafe(value: unknown, path: string, seen: Set<object>): unknown {
  if (value === null || typeof value === "string" || typeof value === "boolean") return value;
  if (typeof value === "number") {
    if (!Number.isFinite(value)) throw new Error(`${path} contains a non-finite number.`);
    return value;
  }
  if (Array.isArray(value)) {
    if (seen.has(value)) throw new Error(`${path} contains a cycle.`);
    seen.add(value);
    const result = value.map((entry, index) => {
      if (entry === undefined) throw new Error(`${path}[${index}] contains undefined.`);
      return jsonSafe(entry, `${path}[${index}]`, seen);
    });
    seen.delete(value);
    return result;
  }
  if (isPlainObject(value)) {
    if (seen.has(value)) throw new Error(`${path} contains a cycle.`);
    seen.add(value);
    const result: Record<string, unknown> = {};
    for (const [key, entry] of Object.entries(value)) {
      if (entry === undefined) continue;
      result[key] = jsonSafe(entry, `${path}.${key}`, seen);
    }
    seen.delete(value);
    return result;
  }
  throw new Error(`${path} contains a non-JSON value (${typeof value}).`);
}

function serializeChild(child: RawChild): SerializedRawChild | undefined {
  if (Array.isArray(child)) {
    return child
      .map((entry) => serializeChild(entry))
      .filter((entry): entry is SerializedRawChild => entry !== undefined);
  }
  if (isRawElement(child)) return serializeRawElement(child);
  if (typeof child === "string" || typeof child === "number") return child;
  return undefined;
}

/** Converts a JSX semantic node into a JSON-safe patch node. */
export function serializeRawElement(element: RawElement): SerializedRawElement {
  const props = jsonSafe(encodePropValue(element.props), `props of <${element.type}>`, new Set<object>());
  if (!isPlainObject(props)) throw new Error(`Props of <${element.type}> did not serialize to an object.`);
  return Object.freeze({
    type: element.type,
    props: Object.freeze(props),
    children: Object.freeze(
      element.children
        .map((child) => serializeChild(child))
        .filter((child): child is SerializedRawChild => child !== undefined),
    ),
    ...(element.key === undefined ? {} : { key: element.key }),
    ...(element.source === undefined ? {} : { source: element.source }),
    ...(element.invocation === undefined ? {} : { invocation: element.invocation }),
  });
}

function deserializeChild(child: SerializedRawChild, path: string): RawChild {
  if (Array.isArray(child)) return child.map((entry, index) => deserializeChild(entry, `${path}[${index}]`));
  if (isSerializedRawElement(child)) return deserializeRawElement(child);
  if (child === null || typeof child === "string" || typeof child === "number" || typeof child === "boolean")
    return child;
  throw new Error(`${path} is not a valid serialized semantic child.`);
}

/** Restores a JSON-safe patch node to the internal immutable semantic element form. */
export function deserializeRawElement(element: SerializedRawElement): RawElement {
  if (!isSerializedRawElement(element)) throw new Error("Invalid serialized semantic element.");
  const props = decodePropValue(jsonSafe(element.props, `props of <${element.type}>`, new Set<object>()));
  if (!isPlainObject(props)) throw new Error(`Props of <${element.type}> are invalid.`);
  return Object.freeze({
    $$typeof: PPTX_UI_ELEMENT,
    type: element.type,
    props: Object.freeze(props),
    children: Object.freeze(element.children.map((child, index) => deserializeChild(child, `children[${index}]`))),
    ...(element.key === undefined ? {} : { key: element.key }),
    ...(element.source === undefined ? {} : { source: element.source }),
    ...(element.invocation === undefined ? {} : { invocation: element.invocation }),
  });
}

function materializePatchNode(node: PatchNode): RawElement {
  if (isRawElement(node)) return canonicalize(node);
  if (isSerializedRawElement(node)) return canonicalize(deserializeRawElement(node));
  throw new Error("Patch node must be a PPTX UI element or a serialized semantic element.");
}

function flattenChildren(children: readonly RawChild[]): RawChild[] {
  const result: RawChild[] = [];
  for (const child of children) {
    if (Array.isArray(child)) result.push(...flattenChildren(child));
    else if (child !== null && child !== undefined && child !== false && child !== true) result.push(child);
  }
  return result;
}

function cloneElement(
  element: RawElement,
  options: { props?: Readonly<Record<string, unknown>>; children?: readonly RawChild[] } = {},
): RawElement {
  const props = Object.freeze(options.props ?? element.props);
  const children = Object.freeze(options.children ?? element.children);
  return Object.freeze({
    $$typeof: PPTX_UI_ELEMENT,
    type: element.type,
    props,
    children,
    ...(element.key === undefined ? {} : { key: element.key }),
    ...(element.source === undefined ? {} : { source: element.source }),
    ...(element.invocation === undefined ? {} : { invocation: element.invocation }),
  });
}

function canonicalize(element: RawElement): RawElement {
  const children = flattenChildren(element.children).map((child) =>
    isRawElement(child) ? canonicalize(child) : child,
  );
  return cloneElement(element, { children });
}

function explicitId(element: RawElement): string | undefined {
  const value = (element.props as { id?: unknown }).id;
  return typeof value === "string" && value.length > 0 ? value : undefined;
}

interface ElementLocation {
  readonly element: RawElement;
  readonly path: readonly number[];
  readonly parent?: RawElement;
  readonly parentPath?: readonly number[];
  readonly index?: number;
}

function findLocation(root: RawElement, id: string): ElementLocation | undefined {
  function visit(
    element: RawElement,
    path: readonly number[],
    parent?: RawElement,
    parentPath?: readonly number[],
    index?: number,
  ): ElementLocation | undefined {
    if (explicitId(element) === id) {
      return {
        element,
        path,
        ...(parent === undefined ? {} : { parent }),
        ...(parentPath === undefined ? {} : { parentPath }),
        ...(index === undefined ? {} : { index }),
      };
    }
    for (let childIndex = 0; childIndex < element.children.length; childIndex += 1) {
      const child = element.children[childIndex];
      if (!isRawElement(child)) continue;
      const found = visit(child, [...path, childIndex], element, path, childIndex);
      if (found) return found;
    }
    return undefined;
  }
  return visit(root, []);
}

function getElementAtPath(root: RawElement, path: readonly number[]): RawElement {
  let current = root;
  for (const index of path) {
    const child = current.children[index];
    if (!isRawElement(child)) throw new Error(`Patch path points to a non-element child at index ${index}.`);
    current = child;
  }
  return current;
}

function replaceAtPath(root: RawElement, path: readonly number[], replacement: RawElement): RawElement {
  if (path.length === 0) return replacement;
  const [head, ...tail] = path;
  if (head === undefined) return replacement;
  const child = root.children[head];
  if (!isRawElement(child)) throw new Error(`Patch path points to a non-element child at index ${head}.`);
  const children = [...root.children];
  children[head] = replaceAtPath(child, tail, replacement);
  return cloneElement(root, { children });
}

function removeAtPath(root: RawElement, path: readonly number[]): RawElement {
  if (path.length === 0) throw new Error("A patch cannot remove the <Deck> root.");
  const parentPath = path.slice(0, -1);
  const index = path[path.length - 1];
  if (index === undefined) throw new Error("Invalid removal path.");
  const parent = getElementAtPath(root, parentPath);
  const children = [...parent.children];
  children.splice(index, 1);
  return replaceAtPath(root, parentPath, cloneElement(parent, { children }));
}

function insertAtPath(root: RawElement, parentPath: readonly number[], index: number, node: RawElement): RawElement {
  const parent = getElementAtPath(root, parentPath);
  if (!Number.isInteger(index) || index < 0 || index > parent.children.length) {
    throw new Error(`Insert index ${index} is outside 0…${parent.children.length}.`);
  }
  const children = [...parent.children];
  children.splice(index, 0, node);
  return replaceAtPath(root, parentPath, cloneElement(parent, { children }));
}

function assertAddressableId(id: string, label: string): void {
  if (!id.trim()) throw new Error(`${label} must be a non-empty explicit element id.`);
}

function collectExplicitIds(root: RawElement): Map<string, RawElement> {
  const ids = new Map<string, RawElement>();
  function visit(element: RawElement): void {
    const id = explicitId(element);
    if (id) {
      if (ids.has(id)) throw new Error(`Duplicate explicit element id in patch tree: ${id}`);
      ids.set(id, element);
    }
    for (const child of element.children) if (isRawElement(child)) visit(child);
  }
  visit(root);
  return ids;
}

function operationTarget(operation: DeckOperation): string {
  return operation.type === "insert-child" ? operation.parentId : operation.targetId;
}

function applyOne(
  root: RawElement,
  operation: DeckOperation,
): { root: RawElement; inverse: DeckOperation; summary: string } {
  if (operation.type === "insert-child") {
    assertAddressableId(operation.parentId, "parentId");
    const parent = findLocation(root, operation.parentId);
    if (!parent) throw new Error(`Patch parent not found: ${operation.parentId}`);
    const canonicalNode = materializePatchNode(operation.node);
    const insertedId = explicitId(canonicalNode);
    if (!insertedId) throw new Error("Inserted nodes must have an explicit id so the operation can be undone.");
    if (findLocation(root, insertedId)) throw new Error(`Inserted node id already exists: ${insertedId}`);
    const index = operation.index ?? parent.element.children.length;
    const next = insertAtPath(root, parent.path, index, canonicalNode);
    collectExplicitIds(next);
    return {
      root: next,
      inverse: { type: "remove-node", targetId: insertedId },
      summary: `Inserted ${insertedId} into ${operation.parentId} at index ${index}.`,
    };
  }

  assertAddressableId(operation.targetId, "targetId");
  const location = findLocation(root, operation.targetId);
  if (!location) throw new Error(`Patch target not found: ${operation.targetId}`);

  if (operation.type === "set-text") {
    const type = location.element.type;
    if (type !== "text" && type !== "span" && type !== "item") {
      throw new Error(
        `set-text requires a <Text>, <Span> or <ListItem> target; ${operation.targetId} is <${pascalType(type)}>.`,
      );
    }
    const [previous] = location.element.children;
    const inverse: DeckOperation =
      location.element.children.length === 1 && typeof previous === "string"
        ? { type: "set-text", targetId: operation.targetId, text: previous }
        : { type: "replace-node", targetId: operation.targetId, node: serializeRawElement(location.element) };
    const replacement = cloneElement(location.element, { children: [operation.text] });
    return {
      root: replaceAtPath(root, location.path, replacement),
      inverse,
      summary: `Updated text in ${operation.targetId}.`,
    };
  }

  if (operation.type === "set-props") {
    const props = { ...location.element.props } as Record<string, unknown>;
    const keys = new Set([...Object.keys(operation.props ?? {}), ...(operation.unset ?? [])]);
    if (keys.has("id"))
      throw new Error("set-props cannot change or unset an element id. Use replace-node with the same id.");
    if (keys.has("children")) throw new Error("children are structural and cannot be changed through set-props.");
    const inverseProps: Record<string, unknown> = {};
    const inverseUnset: string[] = [];
    for (const key of keys) {
      if (Object.prototype.hasOwnProperty.call(props, key)) inverseProps[key] = props[key];
      else inverseUnset.push(key);
    }
    for (const [key, value] of Object.entries(operation.props ?? {})) props[key] = value;
    for (const key of operation.unset ?? []) delete props[key];
    const replacement = cloneElement(location.element, { props });
    return {
      root: replaceAtPath(root, location.path, replacement),
      inverse: {
        type: "set-props",
        targetId: operation.targetId,
        ...(Object.keys(inverseProps).length === 0 ? {} : { props: inverseProps }),
        ...(inverseUnset.length === 0 ? {} : { unset: inverseUnset }),
      },
      summary: `Updated ${keys.size} prop${keys.size === 1 ? "" : "s"} on ${operation.targetId}.`,
    };
  }

  if (operation.type === "replace-node") {
    if (location.path.length === 0) throw new Error("A patch cannot replace the <Deck> root.");
    const replacement = materializePatchNode(operation.node);
    const replacementId = explicitId(replacement);
    if (replacementId !== operation.targetId) {
      throw new Error(`Replacement node must preserve id ${operation.targetId}; received ${replacementId ?? "no id"}.`);
    }
    const next = replaceAtPath(root, location.path, replacement);
    collectExplicitIds(next);
    return {
      root: next,
      inverse: { type: "replace-node", targetId: operation.targetId, node: serializeRawElement(location.element) },
      summary: `Replaced ${operation.targetId} with a new <${replacement.type}> node.`,
    };
  }

  if (operation.type !== "remove-node") {
    throw new Error(`Unsupported patch operation type: ${String((operation as { type?: unknown }).type)}`);
  }

  if (location.path.length === 0) throw new Error("A patch cannot remove the <Deck> root.");
  if (!location.parent || location.parentPath === undefined || location.index === undefined) {
    throw new Error(`Could not resolve the parent of ${operation.targetId}.`);
  }
  const parentId = explicitId(location.parent);
  if (!parentId) {
    throw new Error(`The parent of ${operation.targetId} needs an explicit id so removal can be undone.`);
  }
  return {
    root: removeAtPath(root, location.path),
    inverse: { type: "insert-child", parentId, index: location.index, node: serializeRawElement(location.element) },
    summary: `Removed ${operation.targetId} from ${parentId}.`,
  };
}

/**
 * Applies a typed immutable patch and returns an inverse patch. Patches address
 * explicit semantic ids only, making agent edits reviewable and stable across
 * renderers.
 */
export function applyDeckPatch(
  input: RawElement | import("./deckspec.js").DeckSpec,
  patch: DeckPatch,
  options: ApplyDeckPatchOptions = {},
): AppliedDeckPatch {
  if (patch.schemaVersion !== DECK_PATCH_SCHEMA_VERSION) {
    throw new Error(`Unsupported deck patch schema version: ${String(patch.schemaVersion)}`);
  }
  if (!patch.id.trim()) throw new Error("Patch id must be non-empty.");
  const source = isDeckSpec(input) ? fromDeckSpec(input) : input;
  let root = canonicalize(source);
  collectExplicitIds(root);
  const previousRevision = toDeckSpec(root).provenance.revision;
  if (
    (options.enforceBaseRevision ?? true) &&
    patch.baseRevision !== previousRevision &&
    (!patch.baseRevision || patch.baseRevision !== computeDeckRevision(root))
  ) {
    throw new Error(
      `Deck revision conflict: patch expects ${patch.baseRevision}, current revision is ${previousRevision}.`,
    );
  }

  const inverseOperations: DeckOperation[] = [];
  const audit: PatchAuditEntry[] = [];
  for (let index = 0; index < patch.operations.length; index += 1) {
    const operation = patch.operations[index];
    if (!operation) continue;
    const applied = applyOne(root, operation);
    root = applied.root;
    inverseOperations.unshift(applied.inverse);
    audit.push({
      operationIndex: index,
      operationType: operation.type,
      targetId: operationTarget(operation),
      summary: applied.summary,
    });
  }

  const document = toDeckSpec(root, { source: "patch" });
  const revision = document.provenance.revision;
  return {
    root,
    document,
    previousRevision,
    revision,
    inverse: {
      schemaVersion: DECK_PATCH_SCHEMA_VERSION,
      id: `${patch.id}:undo`,
      baseRevision: revision,
      ...(patch.actor === undefined ? {} : { actor: patch.actor }),
      reason: `Undo ${patch.id}${patch.reason ? `: ${patch.reason}` : ""}`,
      operations: inverseOperations,
    },
    audit,
  };
}
