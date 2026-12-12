// Argument validation and deck inspection helpers shared by the MCP tool host.
import { search } from "pptx-ui/guide";
import type { DeckOperation, DeckSpec, Diagnostic, LayoutNode } from "@pptx-ui/core";
import type { McpContent, McpToolResult } from "./tool-definitions.js";

export class McpToolInputError extends Error {}

export function ok(payload: Record<string, unknown>, extra: readonly McpContent[] = []): McpToolResult {
  return { content: [...extra, { type: "text", text: JSON.stringify(payload) }], structuredContent: payload };
}

export function fail(error: unknown): McpToolResult {
  const message = error instanceof Error ? error.message : String(error);
  const unknown = /^Unknown (component|template) "([^"]+)"/u.exec(message);
  const code = unknown
    ? "UNKNOWN_" + unknown[1]!.toUpperCase()
    : error instanceof McpToolInputError
      ? "INVALID_INPUT"
      : "TOOL_FAILED";
  const suggestions =
    unknown && unknown[2]?.trim()
      ? search(unknown[2], 8)
          .results.filter((hit) => hit.kind === unknown[1])
          .map((hit) => hit.name)
      : [];
  return { ...ok({ error: message, code, suggestions }), isError: true };
}

export function input(message: string): never {
  throw new McpToolInputError(message);
}

export function record(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

export function rejectUnknownArguments(args: Record<string, unknown>, allowed: readonly string[]): void {
  const unknown = Object.keys(args).filter((key) => !allowed.includes(key));
  if (unknown.length > 0)
    input(`Unknown argument${unknown.length > 1 ? "s" : ""}: ${unknown.join(", ")}. Allowed: ${allowed.join(", ")}.`);
}

export function string(value: unknown, field: string): string {
  if (typeof value !== "string" || value.trim().length === 0) input(`${field} must be a non-empty string.`);
  return value;
}

export function optionalEnum<T extends string>(value: unknown, field: string, values: readonly T[]): T | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== "string" || !values.includes(value as T))
    input(`${field} must be one of: ${values.join(", ")}.`);
  return value as T;
}

export function optionalBoolean(value: unknown, field: string): boolean | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== "boolean") input(`${field} must be true or false.`);
  return value;
}

/** Agent-authored trees must name every node so later edits have stable targets. */
export function assertExplicitIds(tree: unknown, path = "tree", seen = new Map<string, string>()): void {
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

export function slideTitle(document: DeckSpec, slideId: string): string | undefined {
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

export function slideIds(document: DeckSpec): string[] {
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

export function parentIndex(document: DeckSpec): Map<string, string> {
  const parents = new Map<string, string>();
  for (const node of Object.values(document.structure.nodes))
    for (const child of node.childIds) parents.set(child, node.id);
  return parents;
}

export function slideOf(document: DeckSpec, nodeId: string, parents = parentIndex(document)): string | undefined {
  let current: string | undefined = nodeId;
  while (current !== undefined) {
    if (document.structure.nodes[current]?.type === "slide") return current;
    current = parents.get(current);
  }
  return undefined;
}

export function outline(document: DeckSpec): Record<string, unknown>[] {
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

export function summarizeDiagnostics(diagnostics: readonly Diagnostic[]): Record<string, unknown> {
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

export function layoutTree(node: LayoutNode): Record<string, unknown> {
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
export function netOperations(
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
