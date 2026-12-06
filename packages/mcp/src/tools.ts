import { readFile, realpath } from "node:fs/promises";
import { relative, sep } from "node:path";
import { guideTopics, isGuideTopic, readGuide } from "pptx-ui/guide";
import {
  applyDeckPatch,
  compile,
  createDeckSpec,
  createSourceMapSpec,
  DECK_PATCH_SCHEMA_VERSION,
  fromDeckSpec,
  isDeckSpec,
  toDeckSpec,
  type CompileResult,
  type DeckOperation,
  type DeckPatch,
  type DeckSpec,
  type Diagnostic,
  type LayoutNode,
  type RawElement,
  type SerializedRawElement,
  type SourceMapSpec,
} from "@pptx-ui/core";
import { deckHandle, elementDefs, layoutEngine, operationSchema, textEngine } from "./schemas.js";
import { sha256, Workspace } from "./workspace.js";

export type McpToolName =
  | "read_guide"
  | "open_deck"
  | "inspect_deck"
  | "check_deck"
  | "edit_deck"
  | "undo_edit"
  | "render_slide"
  | "save_deck"
  | "export_deck";

export type McpContent =
  | { readonly type: "text"; readonly text: string }
  | { readonly type: "image"; readonly data: string; readonly mimeType: string };

export interface McpToolResult {
  readonly content: readonly McpContent[];
  readonly structuredContent: Record<string, unknown>;
  readonly isError?: boolean;
}

export interface McpToolAnnotations {
  readonly title: string;
  readonly readOnlyHint: boolean;
  readonly destructiveHint: boolean;
  readonly idempotentHint: boolean;
  readonly openWorldHint: false;
}

export interface McpToolDefinition {
  readonly name: McpToolName;
  readonly title: string;
  readonly description: string;
  readonly inputSchema: Record<string, unknown>;
  readonly annotations: McpToolAnnotations;
}

/** Loads a TSX/JSX deck module. `pptx-ui mcp` injects the CLI's source loader. */
export type DeckSourceLoaderFunction = (
  absolutePath: string,
  onSource: (file: string) => void,
  projectRoot: string,
) => Promise<RawElement>;

export interface McpToolHostOptions {
  /** Directory every path argument is confined to. Defaults to `process.cwd()`. */
  readonly root?: string;
  /** Required to open `.tsx`, `.ts` or `.jsx` decks. */
  readonly loadSource?: DeckSourceLoaderFunction;
  /** Maximum decks held in memory at once. Defaults to 16. */
  readonly maxOpenDecks?: number;
}

export class McpToolInputError extends Error {}

const SOURCE_EXTENSIONS = [".tsx", ".ts", ".jsx"] as const;
const DECKSPEC_EXTENSIONS = [".json"] as const;
const MAX_UNDO = 200;

function annotations(title: string, readOnly: boolean, destructive = false, idempotent = readOnly): McpToolAnnotations {
  return {
    title,
    readOnlyHint: readOnly,
    destructiveHint: destructive,
    idempotentHint: idempotent,
    openWorldHint: false,
  };
}

const TOOLS: readonly McpToolDefinition[] = Object.freeze([
  {
    name: "read_guide",
    title: "Read the PPTX UI guide",
    description:
      "Read the guide that ships with this installation. Start with topic index; authoring covers TSX decks, editing covers patches, capabilities is the renderer support catalog (JSON).",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      properties: { topic: { type: "string", enum: guideTopics, default: "index" } },
    },
    annotations: annotations("Read the PPTX UI guide", true),
  },
  {
    name: "open_deck",
    title: "Open a deck",
    description:
      "Open a deck and get a handle for the other tools. Pass exactly one of: path (a .tsx/.ts/.jsx deck module or a DeckSpec .json file in the workspace), tree (a new deck as a JSON semantic tree), or document (a DeckSpec object). Returns the slide outline and the current revision. Opening the same path again reloads it from disk.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      properties: {
        path: { type: "string", description: "Workspace-relative path, e.g. deck.tsx or decks/q3.json." },
        tree: {
          allOf: [{ $ref: "#/$defs/element" }, { properties: { type: { const: "deck" } } }],
          description: "Root deck node. Every node needs an explicit props.id.",
        },
        document: { type: "object", description: "A DeckSpec document, e.g. from `pptx-ui source`." },
      },
      $defs: elementDefs,
    },
    annotations: annotations("Open a deck", true, false, true),
  },
  {
    name: "inspect_deck",
    title: "Inspect a deck",
    description:
      "Without slideId: list slides with their titles and text. With slideId: list that slide's nodes in order with id, type, role, parent, text and props. Text nodes include textEdit with the set-text operation and its individual source write-back capability. Use the IDs it returns as edit targets.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      required: ["deck"],
      properties: { deck: deckHandle, slideId: { type: "string" } },
    },
    annotations: annotations("Inspect a deck", true),
  },
  {
    name: "check_deck",
    title: "Check a deck for layout and lint problems",
    description:
      "Compile the deck exactly as `pptx-ui build` does and return diagnostics: overflowing text, overlaps, out-of-slide nodes, low-contrast or undersized text and unsupported features. Pass slideId to limit the report to one slide.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      required: ["deck"],
      properties: { deck: deckHandle, slideId: { type: "string" }, text: textEngine, layout: layoutEngine },
    },
    annotations: annotations("Check a deck", true),
  },
  {
    name: "edit_deck",
    title: "Edit a deck",
    description:
      "Apply typed operations to the open deck in memory. baseRevision must be the revision you last saw; a stale revision is rejected so you never overwrite edits you did not read. Returns the new revision and the diagnostics for every slide the edit touched. Use undo_edit to revert, save_deck to persist.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      required: ["deck", "baseRevision", "operations"],
      properties: {
        deck: deckHandle,
        baseRevision: { type: "string", description: "Revision from open_deck, inspect_deck or the previous edit." },
        operations: { type: "array", minItems: 1, items: { $ref: "#/$defs/operation" } },
        reason: { type: "string", description: "Short human-readable reason, recorded in the audit trail." },
      },
      $defs: { ...elementDefs, operation: operationSchema },
    },
    annotations: annotations("Edit a deck", false, false, false),
  },
  {
    name: "undo_edit",
    title: "Undo the last edit",
    description:
      "Revert the most recent edit_deck calls on an open deck. Undo history lives in memory and covers edits since the deck was opened.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      required: ["deck"],
      properties: { deck: deckHandle, steps: { type: "integer", minimum: 1, default: 1 } },
    },
    annotations: annotations("Undo the last edit", false, false, false),
  },
  {
    name: "render_slide",
    title: "Render a slide",
    description:
      "Render one slide. format png (default) returns an image so you can look at the result; html returns the standalone preview markup; layout returns measured frames and fitted text lines for every node.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      required: ["deck", "slideId"],
      properties: {
        deck: deckHandle,
        slideId: { type: "string" },
        format: { type: "string", enum: ["png", "html", "layout"], default: "png" },
        scale: {
          type: "number",
          exclusiveMinimum: 0,
          maximum: 4,
          default: 1,
          description: "PNG pixels per point. 1 renders a 16:9 slide at 960×540.",
        },
        showFrames: { type: "boolean", default: false, description: "Outline every node frame in the PNG." },
        text: textEngine,
        layout: layoutEngine,
      },
    },
    annotations: annotations("Render a slide", true),
  },
  {
    name: "save_deck",
    title: "Save edits back to the source file",
    description:
      "Persist the in-memory edits to the file the deck was opened from. For TSX decks only literal text and prop edits are written back; the tool refuses (with the reason) when an edited value is computed, comes through a component boundary or the edit is structural. For JSON decks the whole DeckSpec is written. A deck created from a tree needs path (a .json file). Set dryRun to see the diff without writing.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      required: ["deck"],
      properties: {
        deck: deckHandle,
        dryRun: { type: "boolean", default: false },
        path: {
          type: "string",
          description: "Only for decks created from a tree or document: a workspace .json path.",
        },
        overwrite: { type: "boolean", default: false, description: "Allow path to replace an existing file." },
      },
    },
    annotations: annotations("Save edits to source", false, true, false),
  },
  {
    name: "export_deck",
    title: "Export an editable PowerPoint",
    description:
      "Write a native .pptx inside the workspace. Refuses to replace an existing file unless overwrite is true. Set sidecars to also write the HTML preview, diagnostics, layout snapshot and object manifest next to it.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      required: ["deck", "outputPath"],
      properties: {
        deck: deckHandle,
        outputPath: { type: "string", description: "Workspace-relative path ending in .pptx." },
        overwrite: { type: "boolean", default: false },
        sidecars: { type: "boolean", default: false },
        text: textEngine,
        layout: layoutEngine,
      },
    },
    annotations: annotations("Export an editable PowerPoint", false, true, true),
  },
] satisfies McpToolDefinition[]);

export function listMcpTools(): readonly McpToolDefinition[] {
  return TOOLS;
}

const TOOL_NAMES = new Set<string>(TOOLS.map((tool) => tool.name));
export function isMcpToolName(name: string): name is McpToolName {
  return TOOL_NAMES.has(name);
}

type DeckSource =
  | {
      readonly kind: "tsx";
      readonly path: string;
      readonly sourceMap?: SourceMapSpec;
      readonly sourceMapError?: string;
    }
  | { readonly kind: "deckspec"; readonly path: string; readonly fileHash: string }
  | { readonly kind: "memory" };

async function tsxWriteback(projectRoot: string) {
  const { TsxWritebackService } = await import("./tsx-writeback.js");
  const { metricGridSourceEditAdapter } = await import("@pptx-ui/components");
  return {
    service: new TsxWritebackService({ projectRoot }),
    patternAdapters: [metricGridSourceEditAdapter],
  };
}

function mappedLocation(sourceMap: SourceMapSpec, id: string) {
  const entry = sourceMap.sources[id];
  return entry?.invocation ?? entry?.authored;
}

interface OpenDeck {
  readonly handle: string;
  document: DeckSpec;
  /** The document as it exists in the source file (or as created). */
  baseline: DeckSpec;
  source: DeckSource;
  readonly undo: { inverse: DeckPatch; baseline: string; pendingBefore: number }[];
  /** Every operation applied since the last save, in order, including undo inverses. */
  sinceSave: DeckOperation[];
  readonly compiled: Map<string, CompileResult>;
  patchCounter: number;
}

interface Engines {
  readonly text: "skia" | "heuristic";
  readonly layout: "yoga" | "static";
}

function ok(payload: Record<string, unknown>, extra: readonly McpContent[] = []): McpToolResult {
  return { content: [...extra, { type: "text", text: JSON.stringify(payload) }], structuredContent: payload };
}

function fail(error: unknown): McpToolResult {
  const message = error instanceof Error ? error.message : String(error);
  return {
    content: [{ type: "text", text: JSON.stringify({ error: message }) }],
    structuredContent: { error: message },
    isError: true,
  };
}

function input(message: string): never {
  throw new McpToolInputError(message);
}

function record(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function rejectUnknownArguments(args: Record<string, unknown>, allowed: readonly string[]): void {
  const unknown = Object.keys(args).filter((key) => !allowed.includes(key));
  if (unknown.length > 0)
    input(`Unknown argument${unknown.length > 1 ? "s" : ""}: ${unknown.join(", ")}. Allowed: ${allowed.join(", ")}.`);
}

function string(value: unknown, field: string): string {
  if (typeof value !== "string" || value.trim().length === 0) input(`${field} must be a non-empty string.`);
  return value;
}

function optionalEnum<T extends string>(value: unknown, field: string, values: readonly T[]): T | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== "string" || !values.includes(value as T))
    input(`${field} must be one of: ${values.join(", ")}.`);
  return value as T;
}

function optionalBoolean(value: unknown, field: string): boolean | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== "boolean") input(`${field} must be true or false.`);
  return value;
}

/** Agent-authored trees must name every node so later edits have stable targets. */
function assertExplicitIds(tree: unknown, path = "tree", seen = new Map<string, string>()): void {
  if (!record(tree)) input(`${path} must be a node object with type, props and children.`);
  const type = typeof tree.type === "string" ? tree.type : "node";
  const props = tree.props;
  const id = record(props) ? props.id : undefined;
  if (typeof id !== "string" || id.trim().length === 0) {
    input(`${path} (${type}) needs props.id. Every node in a tree needs a stable explicit ID so edits can target it.`);
  }
  const previous = seen.get(id);
  if (previous !== undefined) input(`Duplicate ID ${JSON.stringify(id)} at ${path}; first used at ${previous}.`);
  seen.set(id, path);
  const children = tree.children ?? [];
  if (!Array.isArray(children)) input(`${path}.children must be an array.`);
  const visit = (items: readonly unknown[], prefix: string): void => {
    items.forEach((child, index) => {
      if (Array.isArray(child)) visit(child, `${prefix}[${index}]`);
      else if (record(child)) assertExplicitIds(child, `${prefix}[${index}]`, seen);
    });
  };
  visit(children, `${path}.children`);
}

function slideTitle(document: DeckSpec, slideId: string): string | undefined {
  const slide = document.structure.nodes[slideId];
  if (typeof slide?.props.title === "string") return slide.props.title;
  const queue = [...(slide?.childIds ?? [])];
  let firstText: string | undefined;
  while (queue.length > 0) {
    const id = queue.shift()!;
    const node = document.structure.nodes[id];
    if (!node) continue;
    const text = document.data[id];
    if (node.type === "text" && typeof text === "string") {
      if (node.props.role === "title" || node.props.role === "display") return text;
      firstText ??= text;
    }
    queue.push(...node.childIds);
  }
  return firstText;
}

function slideIds(document: DeckSpec): string[] {
  const ids: string[] = [];
  const visit = (id: string): void => {
    const node = document.structure.nodes[id];
    if (!node) return;
    if (node.type === "slide") ids.push(id);
    else node.childIds.forEach(visit);
  };
  visit(document.structure.rootId);
  return ids;
}

function parentIndex(document: DeckSpec): Map<string, string> {
  const parents = new Map<string, string>();
  for (const node of Object.values(document.structure.nodes))
    for (const child of node.childIds) parents.set(child, node.id);
  return parents;
}

function slideOf(document: DeckSpec, nodeId: string, parents = parentIndex(document)): string | undefined {
  let current: string | undefined = nodeId;
  while (current !== undefined) {
    if (document.structure.nodes[current]?.type === "slide") return current;
    current = parents.get(current);
  }
  return undefined;
}

function outline(document: DeckSpec): Record<string, unknown>[] {
  return slideIds(document).map((id, index) => {
    const texts: string[] = [];
    const queue = [...(document.structure.nodes[id]?.childIds ?? [])];
    let nodeCount = 0;
    while (queue.length > 0) {
      const childId = queue.shift()!;
      const node = document.structure.nodes[childId];
      if (!node) continue;
      nodeCount += 1;
      const text = document.data[childId];
      if (typeof text === "string" && texts.length < 6) texts.push(text.length > 90 ? `${text.slice(0, 87)}…` : text);
      queue.push(...node.childIds);
    }
    const title = slideTitle(document, id);
    return { index: index + 1, id, ...(title === undefined ? {} : { title }), nodeCount, text: texts };
  });
}

function summarizeDiagnostics(diagnostics: readonly Diagnostic[]): Record<string, unknown> {
  return {
    errors: diagnostics.filter((item) => item.severity === "error").length,
    warnings: diagnostics.filter((item) => item.severity === "warning").length,
    diagnostics: diagnostics.map((item) => ({
      severity: item.severity,
      code: item.code,
      message: item.message,
      ...(item.slideId === undefined ? {} : { slideId: item.slideId }),
      ...(item.nodeId === undefined ? {} : { nodeId: item.nodeId }),
      ...(item.suggestion === undefined ? {} : { suggestion: item.suggestion }),
    })),
  };
}

function layoutTree(node: LayoutNode): Record<string, unknown> {
  const round = (value: number) => Math.round(value * 100) / 100;
  return {
    id: node.id,
    type: node.type,
    frame: {
      x: round(node.frame.x),
      y: round(node.frame.y),
      width: round(node.frame.width),
      height: round(node.frame.height),
    },
    ...(node.text
      ? {
          text: node.text.text,
          lines: node.text.lines,
          fontSize: node.text.fontSize,
          ...(node.text.overflowed ? { overflowed: true } : {}),
          ...(node.text.fontSubstituted ? { fontUsed: node.text.fontFamilyUsed } : {}),
        }
      : {}),
    ...(node.shape ? { kind: node.shape.kind } : {}),
    ...(node.children.length > 0 ? { children: node.children.map(layoutTree) } : {}),
  };
}

/**
 * Reduces the operations since the last save to their net effect so source
 * write-back sees one edit per target. Structural operations are kept as-is.
 */
function netOperations(
  operations: readonly DeckOperation[],
  baseline: DeckSpec,
): { operations: DeckOperation[]; structural: boolean } {
  if (operations.some((operation) => operation.type !== "set-text" && operation.type !== "set-props")) {
    return { operations: [...operations], structural: true };
  }
  const texts = new Map<string, string>();
  const props = new Map<string, { props: Record<string, unknown>; unset: Set<string> }>();
  for (const operation of operations) {
    if (operation.type === "set-text") {
      texts.set(operation.targetId, operation.text);
    } else if (operation.type === "set-props") {
      const entry = props.get(operation.targetId) ?? { props: {}, unset: new Set<string>() };
      for (const [key, value] of Object.entries(operation.props ?? {})) {
        entry.props[key] = value;
        entry.unset.delete(key);
      }
      for (const key of operation.unset ?? []) {
        delete entry.props[key];
        entry.unset.add(key);
      }
      props.set(operation.targetId, entry);
    }
  }
  const result: DeckOperation[] = [];
  for (const [targetId, text] of texts) {
    if (baseline.data[targetId] !== text) result.push({ type: "set-text", targetId, text });
  }
  for (const [targetId, entry] of props) {
    const original = baseline.structure.nodes[targetId]?.props ?? {};
    const changed = Object.fromEntries(
      Object.entries(entry.props).filter(([key, value]) => JSON.stringify(original[key]) !== JSON.stringify(value)),
    );
    const unset = [...entry.unset].filter((key) => key in original);
    if (Object.keys(changed).length > 0 || unset.length > 0) {
      result.push({
        type: "set-props",
        targetId,
        ...(Object.keys(changed).length > 0 ? { props: changed } : {}),
        ...(unset.length > 0 ? { unset } : {}),
      });
    }
  }
  return { operations: result, structural: false };
}

/**
 * One MCP tool host owns the open decks for one server process. Requests
 * should be serialized by the caller (the stdio server does this).
 */
export class McpToolHost {
  readonly workspace: Workspace;
  readonly #loadSource: DeckSourceLoaderFunction | undefined;
  readonly #maxOpenDecks: number;
  readonly #decks = new Map<string, OpenDeck>();

  constructor(options: McpToolHostOptions = {}) {
    this.workspace = new Workspace(options.root ?? process.cwd());
    this.#loadSource = options.loadSource;
    this.#maxOpenDecks = options.maxOpenDecks ?? 16;
  }

  listTools(): readonly McpToolDefinition[] {
    return TOOLS;
  }

  async call(name: string, args: Record<string, unknown> = {}): Promise<McpToolResult> {
    try {
      if (!record(args)) input("Tool arguments must be an object.");
      switch (name) {
        case "read_guide":
          return await this.#readGuide(args);
        case "open_deck":
          return await this.#open(args);
        case "inspect_deck":
          return await this.#inspect(args);
        case "check_deck":
          return await this.#check(args);
        case "edit_deck":
          return await this.#edit(args);
        case "undo_edit":
          return await this.#undo(args);
        case "render_slide":
          return await this.#render(args);
        case "save_deck":
          return await this.#save(args);
        case "export_deck":
          return await this.#export(args);
        default:
          return fail(
            new McpToolInputError(`Unknown tool ${JSON.stringify(name)}. Call tools/list for the available tools.`),
          );
      }
    } catch (error) {
      return fail(error);
    }
  }

  #deck(args: Record<string, unknown>): OpenDeck {
    const handle = string(args.deck, "deck");
    const deck = this.#decks.get(handle);
    if (!deck) {
      const open = [...this.#decks.keys()];
      input(
        `No open deck ${JSON.stringify(handle)}. ${open.length > 0 ? `Open decks: ${open.join(", ")}.` : "Call open_deck first."}`,
      );
    }
    return deck;
  }

  #engines(args: Record<string, unknown>): Engines {
    return {
      text: optionalEnum(args.text, "text", ["skia", "heuristic"] as const) ?? "skia",
      layout: optionalEnum(args.layout, "layout", ["yoga", "static"] as const) ?? "yoga",
    };
  }

  async #compile(deck: OpenDeck, engines: Engines): Promise<CompileResult> {
    const key = `${deck.document.provenance.revision}|${engines.text}|${engines.layout}`;
    const cached = deck.compiled.get(key);
    if (cached) return cached;
    const { StaticLayoutEngine, YogaLayoutEngine } = await import("@pptx-ui/layout");
    const { HeuristicTextMeasurer, SkiaTextMeasurer } = await import("@pptx-ui/text");
    let layoutEngine;
    if (engines.layout === "static") {
      layoutEngine = new StaticLayoutEngine();
    } else {
      try {
        layoutEngine = await YogaLayoutEngine.create();
      } catch (error) {
        throw new Error(
          `The yoga layout engine failed to load; pass layout: "static" explicitly. ${error instanceof Error ? error.message : String(error)}`,
          { cause: error },
        );
      }
    }
    let textMeasurer;
    try {
      textMeasurer = engines.text === "heuristic" ? new HeuristicTextMeasurer() : new SkiaTextMeasurer();
    } catch (error) {
      throw new Error(
        `Skia text measurement is unavailable on this machine; pass text: "heuristic" explicitly. ${error instanceof Error ? error.message : String(error)}`,
        { cause: error },
      );
    }
    const compiled = compile(deck.document, { layoutEngine, textMeasurer });
    if (deck.compiled.size > 8) deck.compiled.clear();
    deck.compiled.set(key, compiled);
    return compiled;
  }

  #store(deck: OpenDeck): { discardedUnsavedEdits: boolean } {
    const previous = this.#decks.get(deck.handle);
    if (!previous && this.#decks.size >= this.#maxOpenDecks) {
      const oldest = this.#decks.keys().next().value as string;
      this.#decks.delete(oldest);
    }
    this.#decks.delete(deck.handle);
    this.#decks.set(deck.handle, deck);
    return { discardedUnsavedEdits: previous !== undefined && previous.sinceSave.length > 0 };
  }

  #describe(deck: OpenDeck): Record<string, unknown> {
    const source = deck.source;
    return {
      deck: deck.handle,
      revision: deck.document.provenance.revision,
      source:
        source.kind === "memory"
          ? {
              kind: "memory",
              saveable: false,
              hint: "Call save_deck with a .json path to keep this deck, or export_deck to write a .pptx.",
            }
          : source.kind === "tsx"
            ? {
                kind: "tsx",
                path: source.path,
                saveable: source.sourceMap !== undefined,
                ...(source.sourceMapError ? { notSaveableBecause: source.sourceMapError } : {}),
              }
            : { kind: "deckspec", path: source.path, saveable: true },
      unsavedEdits: deck.sinceSave.length,
      undoDepth: deck.undo.length,
    };
  }

  async #readGuide(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["topic"]);
    const topic = args.topic ?? "index";
    if (!isGuideTopic(topic)) input(`topic must be one of: ${guideTopics.join(", ")}.`);
    const text = await readGuide(topic);
    return {
      content: [{ type: "text", text }],
      structuredContent: topic === "capabilities" ? { topic, catalog: JSON.parse(text) as unknown } : { topic, text },
    };
  }

  async #open(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["path", "tree", "document"]);
    const given = ["path", "tree", "document"].filter((key) => args[key] !== undefined);
    if (given.length !== 1) input("Pass exactly one of path, tree or document.");
    let document: DeckSpec;
    let source: DeckSource;
    let handle: string;
    if (args.path !== undefined) {
      const absolute = await this.workspace.resolve(args.path, "path", [...SOURCE_EXTENSIONS, ...DECKSPEC_EXTENSIONS]);
      handle = this.workspace.display(absolute);
      if (absolute.toLowerCase().endsWith(".json")) {
        const bytes = await readFile(absolute);
        let parsed: unknown;
        try {
          parsed = JSON.parse(bytes.toString("utf8"));
        } catch {
          input(`${handle} is not valid JSON.`);
        }
        if (!isDeckSpec(parsed))
          input(`${handle} is not a DeckSpec document. Create one with \`pptx-ui source <deck.tsx> --out ${handle}\`.`);
        fromDeckSpec(parsed);
        document = parsed;
        source = { kind: "deckspec", path: handle, fileHash: sha256(bytes) };
      } else {
        ({ document, source } = await this.#loadTsx(absolute, handle));
      }
    } else if (args.tree !== undefined) {
      assertExplicitIds(args.tree);
      if ((args.tree as { type?: unknown }).type !== "deck") input('tree must have type "deck" at the root.');
      document = createDeckSpec(args.tree as SerializedRawElement);
      source = { kind: "memory" };
      handle = `deck:${document.structure.rootId}`;
    } else {
      if (!isDeckSpec(args.document))
        input("document must be a DeckSpec (schemaVersion, format, structure, data, assets, provenance).");
      fromDeckSpec(args.document);
      document = args.document;
      source = { kind: "memory" };
      handle = `deck:${document.structure.rootId}`;
    }
    const deck: OpenDeck = {
      handle,
      document,
      baseline: document,
      source,
      undo: [],
      sinceSave: [],
      compiled: new Map(),
      patchCounter: 0,
    };
    const { discardedUnsavedEdits } = this.#store(deck);
    return ok({
      ...this.#describe(deck),
      ...(discardedUnsavedEdits ? { discardedUnsavedEdits: true } : {}),
      slides: outline(document),
      next: "Call inspect_deck with a slideId to get edit targets, render_slide to see a slide, or check_deck for layout problems.",
    });
  }

  async #loadTsx(absolute: string, handle: string): Promise<{ document: DeckSpec; source: DeckSource }> {
    if (!this.#loadSource) {
      input("Opening TSX decks needs the CLI's source loader. Start the server with `pptx-ui mcp`.");
    }
    const files = new Set<string>();
    const root = await this.#loadSource(absolute, (file) => files.add(file), this.workspace.root);
    const document = toDeckSpec(root, { source: "tsx" });
    const cwd = this.workspace.root;
    const fileHashes: Record<string, string> = {};
    for (const file of files) {
      const hash = sha256(await readFile(file));
      // Key by both the loaded and the canonical path; either may appear in source locations.
      for (const candidate of new Set([file, await realpath(file)]))
        fileHashes[relative(cwd, candidate).split(sep).join("/")] = hash;
    }
    try {
      const sourceMap = createSourceMapSpec(root, document.provenance.revision, { projectRoot: cwd, fileHashes });
      return { document, source: { kind: "tsx", path: handle, sourceMap } };
    } catch (error) {
      const reason = error instanceof Error ? error.message : String(error);
      return { document, source: { kind: "tsx", path: handle, sourceMapError: reason } };
    }
  }

  async #inspect(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["deck", "slideId"]);
    const deck = this.#deck(args);
    const { document } = deck;
    if (args.slideId === undefined) {
      return ok({ ...this.#describe(deck), slides: outline(document) });
    }
    const slideId = string(args.slideId, "slideId");
    const slide = document.structure.nodes[slideId];
    if (slide?.type !== "slide")
      input(`No slide ${JSON.stringify(slideId)}. Slides: ${slideIds(document).join(", ")}.`);
    const nodes: (Record<string, unknown> & { id: string; type: string })[] = [];
    const visit = (id: string, parentId: string | undefined, depth: number): void => {
      const node = document.structure.nodes[id];
      if (!node) return;
      const text = document.data[id];
      const { children: _children, ...props } = node.props as Record<string, unknown>;
      nodes.push({
        id,
        type: node.type,
        depth,
        ...(parentId === undefined ? {} : { parentId }),
        ...(typeof node.props.role === "string" ? { role: node.props.role } : {}),
        ...(typeof text === "string" ? { text } : text === undefined ? {} : { data: text }),
        props,
      });
      node.childIds.forEach((child) => visit(child, id, depth + 1));
    };
    visit(slideId, undefined, 0);
    const textNodes = nodes.filter((node) => node.type === "text");
    const writebacks = await this.#textWritebacks(
      deck,
      textNodes.map((node) => node.id),
    );
    for (const node of textNodes) {
      node.textEdit = { operation: "set-text", writeback: writebacks.get(node.id) };
    }
    return ok({ deck: deck.handle, revision: document.provenance.revision, slideId, nodes });
  }

  async #textWritebacks(deck: OpenDeck, ids: readonly string[]) {
    type Writeback =
      | { kind: "literal" | "pattern-adapter" | "deckspec" | "save-as-deckspec" }
      | { kind: "unavailable"; reason: string; explanation: string };
    const result = new Map<string, Writeback>();
    const source = deck.source;
    if (source.kind !== "tsx") {
      for (const id of ids) result.set(id, { kind: source.kind === "memory" ? "save-as-deckspec" : "deckspec" });
      return result;
    }

    const { service, patternAdapters } = await tsxWriteback(this.workspace.root);
    const byFile = new Map<string, string[]>();
    for (const id of ids) {
      const location = source.sourceMap && mappedLocation(source.sourceMap, id);
      if (location) {
        const group = byFile.get(location.file);
        if (group) group.push(id);
        else byFile.set(location.file, [id]);
      } else {
        result.set(id, {
          kind: "unavailable",
          reason: "NO_SOURCE_MAPPING",
          explanation: source.sourceMapError ?? "This node has no mapped source location.",
        });
      }
    }
    if (!source.sourceMap) return result;
    for (const [relativeFile, group] of byFile) {
      try {
        const patches = group.map((id): DeckPatch => {
          const text = deck.document.data[id];
          return {
            schemaVersion: DECK_PATCH_SCHEMA_VERSION,
            id: "inspect-text",
            baseRevision: deck.baseline.provenance.revision,
            operations: [{ type: "set-text", targetId: id, text: typeof text === "string" ? text : "" }],
          };
        });
        const analyses = await service.analyzePatches(
          { document: deck.baseline, sourceMap: source.sourceMap, relativeFile, patternAdapters },
          patches,
        );
        for (const [index, id] of group.entries()) {
          const analysis = analyses[index]!;
          result.set(
            id,
            analysis.supported
              ? { kind: source.sourceMap.sources[id]?.invocation ? "pattern-adapter" : "literal" }
              : { kind: "unavailable", reason: analysis.reason, explanation: analysis.explanation },
          );
        }
      } catch (error) {
        for (const id of group)
          result.set(id, {
            kind: "unavailable",
            reason: "SOURCE_READ_FAILED",
            explanation: error instanceof Error ? error.message : String(error),
          });
      }
    }
    return result;
  }

  async #check(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["deck", "slideId", "text", "layout"]);
    const deck = this.#deck(args);
    const engines = this.#engines(args);
    const compiled = await this.#compile(deck, engines);
    const slideId = args.slideId === undefined ? undefined : string(args.slideId, "slideId");
    if (slideId !== undefined && !compiled.deck.slides.some((slide) => slide.id === slideId)) {
      input(
        `No slide ${JSON.stringify(slideId)}. Slides: ${compiled.deck.slides.map((slide) => slide.id).join(", ")}.`,
      );
    }
    const diagnostics =
      slideId === undefined ? compiled.diagnostics : compiled.diagnostics.filter((item) => item.slideId === slideId);
    return ok({
      deck: deck.handle,
      revision: deck.document.provenance.revision,
      measurement: engines,
      slideCount: compiled.stats.slideCount,
      ...summarizeDiagnostics(diagnostics),
    });
  }

  async #edit(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["deck", "baseRevision", "operations", "reason"]);
    const deck = this.#deck(args);
    const baseRevision = string(args.baseRevision, "baseRevision");
    if (!Array.isArray(args.operations) || args.operations.length === 0) input("operations must be a non-empty array.");
    args.operations.forEach((operation, index) => {
      if (!record(operation) || typeof operation.type !== "string") {
        input(
          `operations[${index}] must be an object with type set-text, set-props, replace-node, remove-node or insert-child.`,
        );
      }
      if (operation.node !== undefined) assertExplicitIds(operation.node, `operations[${index}].node`);
    });
    if (baseRevision !== deck.document.provenance.revision) {
      input(
        `baseRevision is stale: the deck is at ${deck.document.provenance.revision}. Inspect the deck again before editing.`,
      );
    }
    const reason = args.reason === undefined ? undefined : string(args.reason, "reason");
    deck.patchCounter += 1;
    const patch: DeckPatch = {
      schemaVersion: DECK_PATCH_SCHEMA_VERSION,
      id: `mcp-${deck.patchCounter}`,
      baseRevision,
      actor: "mcp",
      ...(reason === undefined ? {} : { reason }),
      operations: args.operations as DeckOperation[],
    };
    const applied = applyDeckPatch(deck.document, patch);
    const compiled = await this.#compile({ ...deck, document: applied.document }, this.#engines({}));
    deck.document = applied.document;
    deck.undo.push({
      inverse: applied.inverse,
      baseline: deck.baseline.provenance.revision,
      pendingBefore: deck.sinceSave.length,
    });
    if (deck.undo.length > MAX_UNDO) deck.undo.shift();
    deck.sinceSave.push(...patch.operations);

    const parents = parentIndex(applied.document);
    const touched = new Set<string>();
    for (const entry of applied.audit) {
      const slide = slideOf(applied.document, entry.targetId, parents) ?? slideOf(deck.baseline, entry.targetId);
      if (slide !== undefined) touched.add(slide);
    }
    const diagnostics = compiled.diagnostics.filter((item) => item.slideId !== undefined && touched.has(item.slideId));
    return ok({
      ...this.#describe(deck),
      previousRevision: applied.previousRevision,
      audit: applied.audit.map((entry) => entry.summary),
      affectedSlides: [...touched],
      ...summarizeDiagnostics(diagnostics),
    });
  }

  async #undo(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["deck", "steps"]);
    const deck = this.#deck(args);
    const steps = args.steps ?? 1;
    if (typeof steps !== "number" || !Number.isSafeInteger(steps) || steps < 1)
      input("steps must be a positive integer.");
    if (steps > deck.undo.length)
      input(`Only ${deck.undo.length} edit${deck.undo.length === 1 ? "" : "s"} can be undone.`);
    const undone: string[] = [];
    for (let index = 0; index < steps; index += 1) {
      const undo = deck.undo.at(-1)!;
      const applied = applyDeckPatch(deck.document, undo.inverse);
      deck.undo.pop();
      deck.document = applied.document;
      if (undo.baseline === deck.baseline.provenance.revision) deck.sinceSave.length = undo.pendingBefore;
      else deck.sinceSave.push(...undo.inverse.operations);
      undone.push(...applied.audit.map((entry) => entry.summary));
    }
    return ok({ ...this.#describe(deck), undone });
  }

  async #render(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["deck", "slideId", "format", "scale", "showFrames", "text", "layout"]);
    const deck = this.#deck(args);
    const slideId = string(args.slideId, "slideId");
    const format = optionalEnum(args.format, "format", ["png", "html", "layout"] as const) ?? "png";
    const scale = args.scale ?? 1;
    if (typeof scale !== "number" || !Number.isFinite(scale) || scale <= 0 || scale > 4)
      input("scale must be a number greater than 0 and at most 4.");
    const showFrames = optionalBoolean(args.showFrames, "showFrames") ?? false;
    const compiled = await this.#compile(deck, this.#engines(args));
    const slide = compiled.deck.slides.find((item) => item.id === slideId);
    if (!slide)
      input(`No slide ${JSON.stringify(slideId)}. Slides: ${compiled.deck.slides.map((item) => item.id).join(", ")}.`);
    const diagnostics = compiled.diagnostics.filter((item) => item.slideId === slideId);
    const base = {
      deck: deck.handle,
      revision: deck.document.provenance.revision,
      slideId,
      ...summarizeDiagnostics(diagnostics),
    };
    if (format === "layout") return ok({ ...base, nodes: slide.nodes.map(layoutTree) });
    if (format === "html") {
      const { renderHtmlDocument } = await import("@pptx-ui/render-html");
      const html = await renderHtmlDocument(
        { ...compiled.deck, slides: [slide] },
        { diagnostics, cwd: this.workspace.root, embedImages: true, showFrames },
      );
      return ok({ ...base, html });
    }
    const { renderSlideImage } = await import("@pptx-ui/render-image");
    const image = await renderSlideImage(compiled.deck, slideId, { scale, cwd: this.workspace.root, showFrames });
    return ok(
      {
        ...base,
        width: image.width,
        height: image.height,
        ...(image.approximations.length > 0 ? { approximations: image.approximations } : {}),
      },
      [{ type: "image", data: Buffer.from(image.bytes).toString("base64"), mimeType: image.mediaType }],
    );
  }

  async #save(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["deck", "dryRun", "path", "overwrite"]);
    const deck = this.#deck(args);
    const dryRun = optionalBoolean(args.dryRun, "dryRun") ?? false;
    const overwrite = optionalBoolean(args.overwrite, "overwrite") ?? false;
    const source = deck.source;

    if (args.path !== undefined) {
      if (source.kind !== "memory")
        input(`path is only for decks created from a tree or document. ${deck.handle} saves to ${source.path}.`);
      const absolute = await this.workspace.resolve(args.path, "path", DECKSPEC_EXTENSIONS);
      await this.workspace.assertWritable(absolute, overwrite);
      const json = `${JSON.stringify(deck.document, null, 2)}\n`;
      const display = this.workspace.display(absolute);
      if (dryRun) return ok({ deck: deck.handle, dryRun: true, path: display, bytes: Buffer.byteLength(json) });
      await this.workspace.writeAtomic(absolute, json);
      const saved: OpenDeck = {
        ...deck,
        handle: display,
        baseline: deck.document,
        sinceSave: [],
        source: { kind: "deckspec", path: display, fileHash: sha256(json) },
      };
      this.#decks.delete(deck.handle);
      this.#store(saved);
      return ok({ ...this.#describe(saved), saved: true, path: display, previousHandle: deck.handle });
    }
    if (source.kind === "memory")
      input("This deck has no source file. Pass path (a workspace .json file) to save it as a DeckSpec.");
    if (deck.sinceSave.length === 0) return ok({ ...this.#describe(deck), saved: false, reason: "No unsaved edits." });

    if (source.kind === "deckspec") {
      const absolute = await this.workspace.resolve(source.path, "path", DECKSPEC_EXTENSIONS);
      const json = `${JSON.stringify(deck.document, null, 2)}\n`;
      if (dryRun) return ok({ deck: deck.handle, dryRun: true, path: source.path, bytes: Buffer.byteLength(json) });
      await this.workspace.writeAtomic(absolute, json, source.fileHash);
      deck.source = { ...source, fileHash: sha256(json) };
      deck.baseline = deck.document;
      deck.sinceSave = [];
      return ok({ ...this.#describe(deck), saved: true, path: source.path });
    }
    return this.#saveTsx(deck, source, dryRun);
  }

  async #saveTsx(
    deck: OpenDeck,
    source: Extract<DeckSource, { kind: "tsx" }>,
    dryRun: boolean,
  ): Promise<McpToolResult> {
    if (!source.sourceMap) {
      return ok({
        ...this.#describe(deck),
        saved: false,
        reason: "NO_SOURCE_MAPPING",
        explanation: source.sourceMapError ?? "The deck has no source map.",
      });
    }
    const net = netOperations(deck.sinceSave, deck.baseline);
    if (net.operations.length === 0) {
      deck.sinceSave = [];
      return ok({ ...this.#describe(deck), saved: false, reason: "No net changes since the last save." });
    }
    const { service, patternAdapters } = await tsxWriteback(this.workspace.root);
    const byFile = new Map<string, DeckOperation[]>();
    for (const operation of net.operations) {
      const targetId = operation.type === "insert-child" ? operation.parentId : operation.targetId;
      const location = mappedLocation(source.sourceMap, targetId);
      if (!location) {
        return ok({
          ...this.#describe(deck),
          saved: false,
          reason: "NO_SOURCE_MAPPING",
          nodeId: targetId,
          explanation: `${targetId} has no source location, so its literal cannot be found.`,
        });
      }
      byFile.set(location.file, [...(byFile.get(location.file) ?? []), operation]);
    }
    const previews: { file: string; token: string; diff: string }[] = [];
    for (const [file, operations] of byFile) {
      const patch: DeckPatch = {
        schemaVersion: DECK_PATCH_SCHEMA_VERSION,
        id: `mcp-save-${deck.patchCounter}`,
        baseRevision: deck.baseline.provenance.revision,
        operations,
      };
      const preview = await service.preview({
        relativeFile: file,
        document: deck.baseline,
        sourceMap: source.sourceMap,
        patch,
        patternAdapters,
      });
      if (!preview.supported) {
        return ok({
          ...this.#describe(deck),
          saved: false,
          reason: preview.reason,
          explanation: preview.explanation,
          ...(preview.nodeId ? { nodeId: preview.nodeId } : {}),
          file,
        });
      }
      previews.push({
        file,
        token: "token" in preview ? preview.token : "",
        diff: "diff" in preview ? preview.diff : "",
      });
    }
    const diff = previews.map((preview) => preview.diff).join("");
    if (dryRun) {
      for (const preview of previews) await service.apply(preview.token, false);
      return ok({ ...this.#describe(deck), dryRun: true, files: previews.map((preview) => preview.file), diff });
    }
    const originals = new Map<string, string>();
    for (const { file } of previews) {
      const path = await this.workspace.resolve(file, "source file", SOURCE_EXTENSIONS);
      originals.set(path, await readFile(path, "utf8"));
    }
    const committed = new Map<string, string>();
    let reloaded: { document: DeckSpec; source: DeckSource };
    try {
      for (const { file, token } of previews) {
        const path = await this.workspace.resolve(file, "source file", SOURCE_EXTENSIONS);
        const saved = await service.apply(token, true);
        if (!saved.applied || !saved.fileHash) throw new Error(`Could not commit ${file}.`);
        committed.set(path, saved.fileHash);
      }
      const absolute = await this.workspace.resolve(source.path, "path", SOURCE_EXTENSIONS);
      reloaded = await this.#loadTsx(absolute, deck.handle);
      if (reloaded.document.provenance.revision !== deck.document.provenance.revision)
        throw new Error("The rewritten source compiles to a different deck than the edited one.");
    } catch (error) {
      const rollbacks = await Promise.allSettled(
        [...committed].map(([path, hash]) => this.workspace.writeAtomic(path, originals.get(path)!, hash)),
      );
      const rollbackFailed = rollbacks.some((result) => result.status === "rejected");
      return ok({
        ...this.#describe(deck),
        saved: false,
        reason: "VERIFICATION_FAILED",
        explanation: `${error instanceof Error ? error.message : String(error)} ${rollbackFailed ? "Some source files changed during rollback and require inspection." : "The original files were preserved."}`,
        diff,
      });
    }
    deck.baseline = reloaded.document;
    deck.document = reloaded.document;
    deck.source = reloaded.source;
    deck.sinceSave = [];
    deck.compiled.clear();
    return ok({ ...this.#describe(deck), saved: true, files: previews.map((preview) => preview.file), diff });
  }

  async #export(args: Record<string, unknown>): Promise<McpToolResult> {
    rejectUnknownArguments(args, ["deck", "outputPath", "overwrite", "sidecars", "text", "layout"]);
    const deck = this.#deck(args);
    const engines = this.#engines(args);
    const overwrite = optionalBoolean(args.overwrite, "overwrite") ?? false;
    const sidecars = optionalBoolean(args.sidecars, "sidecars") ?? false;
    const outputPath = await this.workspace.resolve(args.outputPath, "outputPath", [".pptx"]);
    const stem = outputPath.replace(/\.pptx$/iu, "");
    const targets = [
      outputPath,
      ...(sidecars
        ? [".html", ".diagnostics.json", ".layout.json", ".manifest.json"].map((suffix) => `${stem}${suffix}`)
        : []),
    ];
    for (const target of targets) await this.workspace.assertWritable(target, overwrite);
    const { renderPresentation } = await import("pptx-ui/node");
    const exported = await renderPresentation(deck.document, {
      outputPath,
      cwd: this.workspace.root,
      layout: engines.layout,
      text: engines.text,
      strict: true,
      writeManifest: sidecars,
      ...(sidecars ? {} : { previewPath: false, diagnosticsPath: false, layoutSnapshotPath: false }),
    });
    const written = [
      exported.outputPath,
      exported.previewPath,
      exported.diagnosticsPath,
      exported.layoutSnapshotPath,
      exported.manifestPath,
    ]
      .filter((path): path is string => path !== undefined)
      .map((path) => this.workspace.display(path));
    return ok({
      deck: deck.handle,
      revision: deck.document.provenance.revision,
      measurement: engines,
      outputPath: this.workspace.display(exported.outputPath),
      files: written,
      slideCount: exported.compile.stats.slideCount,
      ...summarizeDiagnostics(exported.compile.diagnostics),
    });
  }
}
