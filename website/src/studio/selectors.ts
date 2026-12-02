import type { DeckSpec, DeckSpecNode } from "@pptx-ui/core";

export interface NodePlacement {
  readonly parentId: string;
  readonly index: number;
}

export interface StudioSlide {
  readonly node: DeckSpecNode;
  readonly index: number;
  readonly title: string;
}

export function nodeById(document: DeckSpec, nodeId: string): DeckSpecNode | undefined {
  return document.structure.nodes[nodeId];
}

export function childrenOf(document: DeckSpec, nodeId: string): readonly DeckSpecNode[] {
  const node = nodeById(document, nodeId);
  if (!node) return [];
  const children: DeckSpecNode[] = [];
  for (const childId of node.childIds) {
    const child = nodeById(document, childId);
    if (child) children.push(child);
  }
  return children;
}

export function boundText(document: DeckSpec, nodeId: string): string | undefined {
  const value = document.data[nodeId];
  return typeof value === "string" ? value : undefined;
}

export function parentIndex(document: DeckSpec): ReadonlyMap<string, NodePlacement> {
  const parents = new Map<string, NodePlacement>();
  for (const node of Object.values(document.structure.nodes)) {
    node.childIds.forEach((childId, index) => parents.set(childId, { parentId: node.id, index }));
  }
  return parents;
}

export function ancestorIds(document: DeckSpec, nodeId: string): readonly string[] {
  const parents = parentIndex(document);
  const ancestors: string[] = [];
  let current = parents.get(nodeId)?.parentId;
  while (current !== undefined) {
    ancestors.push(current);
    current = parents.get(current)?.parentId;
  }
  return ancestors;
}

export function enclosingSlide(document: DeckSpec, nodeId: string): DeckSpecNode | undefined {
  const node = nodeById(document, nodeId);
  if (node?.type === "slide") return node;
  for (const ancestorId of ancestorIds(document, nodeId)) {
    const ancestor = nodeById(document, ancestorId);
    if (ancestor?.type === "slide") return ancestor;
  }
  return undefined;
}

function descendants(document: DeckSpec, rootId: string): readonly DeckSpecNode[] {
  const result: DeckSpecNode[] = [];
  const pending = [...(nodeById(document, rootId)?.childIds ?? [])].reverse();
  while (pending.length > 0) {
    const id = pending.pop();
    if (!id) continue;
    const node = nodeById(document, id);
    if (!node) continue;
    result.push(node);
    for (let index = node.childIds.length - 1; index >= 0; index -= 1) {
      const childId = node.childIds[index];
      if (childId) pending.push(childId);
    }
  }
  return result;
}

function titleForSlide(document: DeckSpec, slide: DeckSpecNode, position: number): string {
  const nodes = descendants(document, slide.id);
  const conventionalTitle = nodes.find((node) => node.type === "text" && node.id.endsWith("--header--title"));
  const roleTitle = nodes.find((node) => node.type === "text" && node.props.role === "title");
  const title = boundText(document, conventionalTitle?.id ?? roleTitle?.id ?? "");
  if (title?.trim()) return title;
  const authoredTitle = slide.props.title;
  return typeof authoredTitle === "string" && authoredTitle.trim() ? authoredTitle : `Slide ${position + 1}`;
}

/** Returns slides in semantic document order without creating a parallel slide model. */
export function slides(document: DeckSpec): readonly StudioSlide[] {
  const result: StudioSlide[] = [];
  const rootId = document.structure.rootId;
  const pending = [rootId];
  while (pending.length > 0) {
    const id = pending.pop();
    if (!id) continue;
    const node = nodeById(document, id);
    if (!node) continue;
    if (node.type === "slide") {
      result.push({ node, index: result.length, title: titleForSlide(document, node, result.length) });
      continue;
    }
    for (let index = node.childIds.length - 1; index >= 0; index -= 1) {
      const childId = node.childIds[index];
      if (childId) pending.push(childId);
    }
  }
  return result;
}

export function nearestSurvivingNodeId(
  previousDocument: DeckSpec,
  nextDocument: DeckSpec,
  nodeId: string,
): string | undefined {
  if (nodeById(nextDocument, nodeId)) return nodeId;
  return ancestorIds(previousDocument, nodeId).find((ancestorId) => nodeById(nextDocument, ancestorId) !== undefined);
}

export function editableTextNodes(document: DeckSpec, slideId: string): readonly DeckSpecNode[] {
  return descendants(document, slideId).filter(
    (node) => node.type === "text" && boundText(document, node.id) !== undefined,
  );
}
