import { CHART_KINDS, PRIMITIVE_TYPES, SHAPE_KINDS } from "@pptx-ui/core";

/** Shared JSON Schema fragments. Every tool schema is self-contained via `$defs`. */
const element = {
  type: "object",
  description: "A semantic node. Every node needs a unique, stable props.id so later edits can target it.",
  required: ["type", "props"],
  additionalProperties: false,
  properties: {
    type: { type: "string", enum: PRIMITIVE_TYPES },
    props: {
      type: "object",
      required: ["id"],
      description: `Primitive props in points. Text nodes take role (display, title, heading, body, caption, label, mono, or a theme role). Shapes take kind (${SHAPE_KINDS.join(", ")}). Charts take kind (${CHART_KINDS.join(", ")}). Layout lives in style (padding, gap, direction, width, height, backgroundColor…).`,
      properties: {
        id: { type: "string", minLength: 1 },
        role: { type: "string" },
        style: { type: "object" },
      },
    },
    children: { type: "array", items: { $ref: "#/$defs/child" } },
  },
} as const;

const child = { anyOf: [{ $ref: "#/$defs/element" }, { type: "string" }, { type: "number" }] } as const;

export const elementDefs = { element, child } as const;

const targetId = { type: "string", minLength: 1, description: "Explicit node ID from inspect_deck." } as const;

export const operationSchema = {
  oneOf: [
    {
      type: "object",
      title: "set-text",
      description: "Replace the text of a text node.",
      required: ["type", "targetId", "text"],
      additionalProperties: false,
      properties: { type: { const: "set-text" }, targetId, text: { type: "string" } },
    },
    {
      type: "object",
      title: "set-props",
      description:
        "Merge props into a node and optionally remove props by name. Nested objects such as style are replaced as a whole.",
      required: ["type", "targetId"],
      additionalProperties: false,
      properties: {
        type: { const: "set-props" },
        targetId,
        props: { type: "object" },
        unset: { type: "array", items: { type: "string" } },
      },
    },
    {
      type: "object",
      title: "replace-node",
      description: "Replace a node and its subtree.",
      required: ["type", "targetId", "node"],
      additionalProperties: false,
      properties: { type: { const: "replace-node" }, targetId, node: { $ref: "#/$defs/element" } },
    },
    {
      type: "object",
      title: "remove-node",
      description: "Remove a node and its subtree.",
      required: ["type", "targetId"],
      additionalProperties: false,
      properties: { type: { const: "remove-node" }, targetId },
    },
    {
      type: "object",
      title: "insert-child",
      description: "Insert a new node under parentId. Omit index to append.",
      required: ["type", "parentId", "node"],
      additionalProperties: false,
      properties: {
        type: { const: "insert-child" },
        parentId: targetId,
        node: { $ref: "#/$defs/element" },
        index: { type: "integer", minimum: 0 },
      },
    },
  ],
} as const;

export const deckHandle = {
  type: "string",
  minLength: 1,
  description:
    "Handle returned by open_deck: the workspace-relative path for files, or deck:<id> for decks created from a tree.",
} as const;

export const textEngine = {
  type: "string",
  enum: ["skia", "heuristic"],
  description:
    "Text measurement. skia (default) matches `pptx-ui build`; heuristic needs no native fonts but is less exact.",
} as const;

export const layoutEngine = {
  type: "string",
  enum: ["yoga", "static"],
  description: "Layout engine. yoga (default) matches `pptx-ui build`.",
} as const;
