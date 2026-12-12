// MCP tool names, result shapes and the JSON schemas each tool accepts.
import { guideTopics } from "pptx-ui/guide";
import { deckHandle, elementDefs, layoutEngine, operationSchema, textEngine } from "./schemas.js";

export type McpToolName =
  | "search_library"
  | "plan_deck"
  | "component_reference"
  | "create_from_template"
  | "read_template"
  | "doctor"
  | "review_deck"
  | "contact_sheet"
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

const phrase = { type: "string", minLength: 1 };
function referenceTool(
  name: McpToolName,
  title: string,
  description: string,
  properties: Record<string, unknown>,
  required: string[] = [],
): McpToolDefinition {
  return {
    name,
    title,
    description,
    inputSchema: { type: "object", additionalProperties: false, properties, required },
    annotations: annotations(title, true),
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
  referenceTool(
    "search_library",
    "Search the library",
    "Rank installed components, templates, guides and themes by a short description of what you want to show.",
    { query: phrase, limit: { type: "integer", minimum: 1, maximum: 100 } },
    ["query"],
  ),
  referenceTool(
    "plan_deck",
    "Plan a deck",
    "Turn a brief into a starting template, slide outline and authoring checks without writing files.",
    { query: phrase },
    ["query"],
  ),
  referenceTool(
    "component_reference",
    "Read a component reference",
    "Get typed props, constraints and examples. Omit name for the catalog.",
    { name: phrase, detail: { type: "string", enum: ["brief", "compact", "full"] } },
  ),
  referenceTool(
    "read_template",
    "Read a template",
    "List installed templates or request a complete editable TSX source by name.",
    { name: phrase },
  ),
  {
    name: "create_from_template",
    title: "Create a deck from a template",
    description:
      "Copy a bundled template into a new workspace .tsx file. Never replaces an existing file. Use open_deck on the returned path.",
    inputSchema: {
      type: "object",
      additionalProperties: false,
      properties: {
        name: phrase,
        path: { type: "string", description: "New workspace-relative TSX file, e.g. deck.tsx" },
      },
      required: ["name", "path"],
    },
    annotations: annotations("Create a deck from a template", false),
  },
  referenceTool(
    "doctor",
    "Check project setup",
    "Check the workspace and agent instructions without installing anything.",
    { agentsOnly: { type: "boolean" } },
  ),
  referenceTool(
    "review_deck",
    "Review a deck",
    "Review design, audit accessibility and compatibility, explain layout or suggest improvements. Mode fix returns proposed revision-checked patches without applying edits.",
    {
      deck: deckHandle,
      mode: { type: "string", enum: ["review", "audit", "explain", "suggest", "fix"] },
      slideId: phrase,
      nodeId: phrase,
      text: textEngine,
      layout: layoutEngine,
    },
    ["deck"],
  ),
  referenceTool(
    "contact_sheet",
    "Preview visible slides",
    "Inspect up to twelve labeled slides at once. Request further pages by number. Use render_slide for details.",
    {
      deck: deckHandle,
      page: { type: "integer", minimum: 1 },
      showFrames: { type: "boolean" },
      text: textEngine,
      layout: layoutEngine,
    },
    ["deck"],
  ),
] satisfies McpToolDefinition[]);

export function listMcpTools(): readonly McpToolDefinition[] {
  return TOOLS;
}

export const TOOL_NAMES = new Set<string>(TOOLS.map((tool) => tool.name));
export function isMcpToolName(name: string): name is McpToolName {
  return TOOL_NAMES.has(name);
}
