// MCP tool names, result shapes and the JSON schemas each tool accepts.
import { guideTopics } from "pptx-ui/guide";
import { deckHandle, elementDefs, layoutEngine, operationSchema, textEngine } from "./schemas.js";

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

export function annotations(
  title: string,
  readOnly: boolean,
  destructive = false,
  idempotent = readOnly,
): McpToolAnnotations {
  return {
    title,
    readOnlyHint: readOnly,
    destructiveHint: destructive,
    idempotentHint: idempotent,
    openWorldHint: false,
  };
}

export const TOOLS: readonly McpToolDefinition[] = Object.freeze([
  {
    name: "read_guide",
    title: "Read the PPTX UI guide",
    description:
      "Read the guide that ships with this installation. Use topic components to list examples or supply component for a TSX deck. Start with topic index, authoring covers TSX decks, editing covers patches, capabilities is the renderer support catalog (JSON).",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      properties: {
        component: { type: "string", description: "Component name, e.g. Kpi, with topic components." },
        topic: { type: "string", enum: guideTopics, default: "index" },
      },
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

export const TOOL_NAMES = new Set<string>(TOOLS.map((tool) => tool.name));
export function isMcpToolName(name: string): name is McpToolName {
  return TOOL_NAMES.has(name);
}
