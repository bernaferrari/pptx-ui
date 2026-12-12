import { readFile, realpath, writeFile, mkdir } from "node:fs/promises";
import { dirname, relative, sep } from "node:path";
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
  type RawElement,
  type SerializedRawElement,
  type SourceMapSpec,
} from "@pptx-ui/core";
import { sha256, Workspace } from "./workspace.js";
import { TOOLS, type McpToolDefinition, type McpToolResult } from "./tool-definitions.js";
import {
  McpToolInputError,
  assertExplicitIds,
  fail,
  input,
  layoutTree,
  netOperations,
  ok,
  optionalBoolean,
  optionalEnum,
  outline,
  parentIndex,
  record,
  rejectUnknownArguments,
  slideIds,
  slideOf,
  string,
  summarizeDiagnostics,
} from "./tool-helpers.js";

export {
  isMcpToolName,
  listMcpTools,
  type McpContent,
  type McpToolAnnotations,
  type McpToolDefinition,
  type McpToolName,
  type McpToolResult,
} from "./tool-definitions.js";
export { McpToolInputError } from "./tool-helpers.js";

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

const SOURCE_EXTENSIONS = [".tsx", ".ts", ".jsx"] as const;
const DECKSPEC_EXTENSIONS = [".json"] as const;
const MAX_UNDO = 200;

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
  const { metricGridSourceEditAdapter } = await import("pptx-ui/studio-protocol");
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
        case "search_library": {
          rejectUnknownArguments(args, ["query", "limit"]);
          const { search } = await import("pptx-ui/guide");
          const limit = args.limit ?? 8;
          if (typeof limit !== "number" || !Number.isInteger(limit) || limit < 1 || limit > 100)
            input("limit must be an integer from 1 to 100.");
          return ok({ ...search(string(args.query, "query"), limit) });
        }
        case "plan_deck": {
          rejectUnknownArguments(args, ["query"]);
          const { plan } = await import("pptx-ui/guide");
          return ok({ ...plan(string(args.query, "query")) });
        }
        case "component_reference": {
          rejectUnknownArguments(args, ["name", "detail"]);
          const { component, listComponents } = await import("pptx-ui/guide");
          const detail = optionalEnum(args.detail, "detail", ["brief", "compact", "full"] as const);
          return ok({
            ...(args.name === undefined ? listComponents(detail) : component(string(args.name, "name"), detail)),
          });
        }
        case "read_template": {
          rejectUnknownArguments(args, ["name"]);
          const { templateSource, templateCatalog } = await import("create-pptx-ui");
          return ok(
            args.name === undefined
              ? { templates: await templateCatalog() }
              : { name: args.name, source: await templateSource(string(args.name, "name")) },
          );
        }
        case "create_from_template": {
          rejectUnknownArguments(args, ["name", "path"]);
          const path = await this.workspace.resolve(args.path, "path", [".tsx"]);
          const name = string(args.name, "name");
          const { templateSource } = await import("create-pptx-ui");
          const source = await templateSource(name);
          if (await this.workspace.exists(path)) input("Choose a new .tsx path. This file already exists.");
          await mkdir(dirname(path), { recursive: true });
          await writeFile(path, source, { flag: "wx" });
          return ok({ name, path: this.workspace.display(path), next: "Call open_deck with this path." });
        }
        case "doctor": {
          rejectUnknownArguments(args, ["agentsOnly"]);
          const { doctor } = await import("create-pptx-ui");
          return ok({ ...(await doctor(this.workspace.root, optionalBoolean(args.agentsOnly, "agentsOnly"))) });
        }
        case "review_deck": {
          rejectUnknownArguments(args, ["deck", "mode", "slideId", "nodeId", "layout", "text"]);
          const deck = this.#deck(args);
          const mode =
            optionalEnum(args.mode, "mode", ["review", "audit", "explain", "suggest", "fix"] as const) ?? "review";
          const { reviewDeck } = await import("pptx-ui/node");
          return ok({
            ...reviewDeck(await this.#compile(deck, this.#engines(args)), mode, {
              source: fromDeckSpec(deck.document),
              ...(args.slideId === undefined ? {} : { slide: string(args.slideId, "slideId") }),
              ...(args.nodeId === undefined ? {} : { node: string(args.nodeId, "nodeId") }),
            }),
          });
        }
        case "contact_sheet": {
          rejectUnknownArguments(args, ["deck", "page", "layout", "text", "showFrames"]);
          const deck = this.#deck(args);
          const page = args.page ?? 1;
          if (typeof page !== "number" || !Number.isInteger(page) || page < 1)
            input("page must be a positive integer.");
          const { renderContactSheet } = await import("./render-image/index.js");
          const { bytes, ...info } = await renderContactSheet((await this.#compile(deck, this.#engines(args))).deck, {
            page,
            cwd: this.workspace.root,
            showFrames: optionalBoolean(args.showFrames, "showFrames") ?? false,
          });
          return ok({ ...info, revision: deck.document.provenance.revision }, [
            { type: "image", data: Buffer.from(bytes).toString("base64"), mimeType: "image/png" },
          ]);
        }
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
    const { StaticLayoutEngine, YogaLayoutEngine } = await import("pptx-ui/layout");
    const { HeuristicTextMeasurer, SkiaTextMeasurer } = await import("pptx-ui/text");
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
    const { checkImageContrast } = await import("pptx-ui/node");
    const compiled = await checkImageContrast(compile(deck.document, { layoutEngine, textMeasurer }), {
      cwd: this.workspace.root,
    });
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
    rejectUnknownArguments(args, ["topic", "component"]);
    const topic = args.topic ?? "index";
    if (!isGuideTopic(topic)) input(`topic must be one of: ${guideTopics.join(", ")}.`);
    if (args.component !== undefined && (topic !== "components" || typeof args.component !== "string"))
      input("Use a component name with topic components.");
    const text = await readGuide(topic, args.component);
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
      const { renderHtmlDocument } = await import("pptx-ui/render-html");
      const html = await renderHtmlDocument(
        { ...compiled.deck, slides: [slide] },
        { diagnostics, cwd: this.workspace.root, embedImages: true, showFrames },
      );
      return ok({ ...base, html });
    }
    const { renderSlideImage } = await import("./render-image/index.js");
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
