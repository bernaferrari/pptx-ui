import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import {
  applyDeckPatch,
  compile,
  computeDeckRevision,
  fromDeckSpec,
  isDeckSpec,
  lintDeck,
  toDeckSpec,
  type CompileInput,
  type DeckPatch,
  type DeckSpec,
  type Diagnostic,
} from "@pptx-ui/core";
import { StaticLayoutEngine, YogaLayoutEngine } from "@pptx-ui/layout";
import { renderPresentation } from "@pptx-ui/node";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "@pptx-ui/text";

export type McpToolName =
  | "inspect_deck"
  | "compile_deck"
  | "lint_deck"
  | "patch_deck"
  | "render_slide"
  | "export_deck";

export interface McpToolResult {
  readonly content: readonly [{ type: "text"; text: string }];
  readonly structuredContent: Record<string, unknown>;
  readonly isError?: boolean;
}

const TOOLS: Array<{ name: McpToolName; description: string; inputSchema: Record<string, unknown> }> = [
  {
    name: "inspect_deck",
    description: "Return DeckSpec structure, node IDs, revision and provenance.",
    inputSchema: {
      type: "object",
      properties: {
        spec: { type: "object", description: "A DeckSpec document" },
      },
      required: ["spec"],
    },
  },
  {
    name: "compile_deck",
    description: "Compile a DeckSpec with the shipped layout/text engines.",
    inputSchema: {
      type: "object",
      properties: {
        spec: { type: "object" },
        layout: { type: "string", enum: ["yoga", "static"] },
        text: { type: "string", enum: ["heuristic", "skia"] },
      },
      required: ["spec"],
    },
  },
  {
    name: "lint_deck",
    description: "Compile and return diagnostics for a DeckSpec.",
    inputSchema: {
      type: "object",
      properties: {
        spec: { type: "object" },
        layout: { type: "string", enum: ["yoga", "static"] },
      },
      required: ["spec"],
    },
  },
  {
    name: "patch_deck",
    description: "Apply a typed DeckPatch to a DeckSpec and return the new document plus inverse.",
    inputSchema: {
      type: "object",
      properties: {
        spec: { type: "object" },
        patch: { type: "object" },
      },
      required: ["spec", "patch"],
    },
  },
  {
    name: "render_slide",
    description: "Return layout frames, text and diagnostics for one slide. Does not write files.",
    inputSchema: {
      type: "object",
      properties: {
        spec: { type: "object" },
        slideId: { type: "string" },
        layout: { type: "string", enum: ["yoga", "static"] },
      },
      required: ["spec", "slideId"],
    },
  },
  {
    name: "export_deck",
    description: "Write a PPTX (and optional sidecars) and return paths plus diagnostics.",
    inputSchema: {
      type: "object",
      properties: {
        spec: { type: "object" },
        outputPath: { type: "string" },
        layout: { type: "string", enum: ["yoga", "static"] },
        text: { type: "string", enum: ["heuristic", "skia"] },
      },
      required: ["spec", "outputPath"],
    },
  },
];

export function listMcpTools(): typeof TOOLS {
  return TOOLS;
}

function asSpec(value: unknown): DeckSpec {
  if (!isDeckSpec(value)) throw new Error("Tool argument `spec` must be a DeckSpec document.");
  return value;
}

async function layoutEngine(name?: string) {
  if (name === "static") return new StaticLayoutEngine();
  try {
    return await YogaLayoutEngine.create();
  } catch {
    return new StaticLayoutEngine();
  }
}

function textMeasurer(name?: string) {
  return name === "skia" ? new SkiaTextMeasurer() : new HeuristicTextMeasurer();
}

function ok(payload: Record<string, unknown>): McpToolResult {
  return {
    content: [{ type: "text", text: JSON.stringify(payload) }],
    structuredContent: payload,
  };
}

function fail(error: unknown): McpToolResult {
  const message = error instanceof Error ? error.message : String(error);
  return {
    content: [{ type: "text", text: JSON.stringify({ error: message }) }],
    structuredContent: { error: message },
    isError: true,
  };
}

export async function callMcpTool(name: string, args: Record<string, unknown> = {}): Promise<McpToolResult> {
  try {
    if (name === "inspect_deck") {
      const spec = asSpec(args.spec);
      const root = fromDeckSpec(spec);
      return ok({
        format: spec.format,
        revision: spec.provenance.revision,
        recomputedRevision: computeDeckRevision(root),
        rootId: spec.structure.rootId,
        nodeIds: Object.keys(spec.structure.nodes),
        dataIds: Object.keys(spec.data),
        assetIds: Object.keys(spec.assets),
        provenance: spec.provenance,
      });
    }

    if (name === "compile_deck" || name === "lint_deck") {
      const spec = asSpec(args.spec);
      const compiled = compile(spec, {
        layoutEngine: await layoutEngine(typeof args.layout === "string" ? args.layout : undefined),
        textMeasurer: textMeasurer(typeof args.text === "string" ? args.text : undefined),
      });
      return ok({
        revision: spec.provenance.revision,
        sourceRevision: compiled.deck.sourceRevision,
        layoutEngine: compiled.stats.layoutEngine,
        slideCount: compiled.stats.slideCount,
        overflowCount: compiled.stats.overflowCount,
        slideIds: compiled.deck.slides.map((slide) => slide.id),
        diagnostics: compiled.diagnostics,
      });
    }

    if (name === "patch_deck") {
      const spec = asSpec(args.spec);
      const applied = applyDeckPatch(spec, args.patch as DeckPatch);
      return ok({
        revision: applied.revision,
        previousRevision: applied.previousRevision,
        audit: applied.audit,
        inverse: applied.inverse,
        document: applied.document,
        nodeIds: Object.keys(applied.document.structure.nodes),
        diagnostics: [] as Diagnostic[],
      });
    }

    if (name === "render_slide") {
      const spec = asSpec(args.spec);
      const slideId = String(args.slideId ?? "");
      const compiled = compile(spec, {
        layoutEngine: await layoutEngine(typeof args.layout === "string" ? args.layout : undefined),
        textMeasurer: textMeasurer("heuristic"),
      });
      const slide = compiled.deck.slides.find((item) => item.id === slideId);
      if (!slide) throw new Error(`Slide not found: ${slideId}`);
      return ok({
        revision: spec.provenance.revision,
        sourceRevision: compiled.deck.sourceRevision,
        slideId: slide.id,
        diagnostics: compiled.diagnostics.filter((diagnostic) => diagnostic.slideId === slide.id),
        nodes: slide.nodes.map((node) => ({
          id: node.id,
          type: node.type,
          frame: node.frame,
          ...(node.text === undefined ? {} : { text: node.text.text }),
        })),
      });
    }

    if (name === "export_deck") {
      const spec = asSpec(args.spec);
      const outputPath = resolve(String(args.outputPath ?? ""));
      if (!outputPath) throw new Error("export_deck requires outputPath.");
      await mkdir(dirname(outputPath), { recursive: true });
      const exported = await renderPresentation(spec, {
        outputPath,
        layout: args.layout === "static" ? "static" : "yoga",
        text: args.text === "skia" ? "skia" : "heuristic",
        writeManifest: true,
      });
      return ok({
        revision: spec.provenance.revision,
        sourceRevision: exported.compile.deck.sourceRevision,
        outputPath: exported.outputPath,
        diagnostics: exported.compile.diagnostics,
        slideIds: exported.compile.deck.slides.map((slide) => slide.id),
      });
    }

    throw new Error(`Unknown MCP tool: ${name}`);
  } catch (error) {
    return fail(error);
  }
}

export function specFromInput(input: CompileInput): DeckSpec {
  return isDeckSpec(input) ? input : toDeckSpec(input);
}
