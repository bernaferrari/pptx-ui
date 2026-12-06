import {
  formatDiagnostic,
  type CompileResult,
  type Diagnostic,
  type Frame,
  type LayoutDeck,
  type LayoutNode,
  type LayoutSnapshot,
  type LayoutSnapshotNode,
} from "@pptx-ui/core";
export {
  createLayoutSnapshot,
  type LayoutSnapshot,
  type LayoutSnapshotNode,
  type LayoutSnapshotSlide,
  type SnapshotOptions,
} from "@pptx-ui/core";

export type LayoutDifferenceKind =
  | "deck-resized"
  | "slide-reordered"
  | "node-reordered"
  | "text-fit-changed"
  | "slide-added"
  | "slide-removed"
  | "node-added"
  | "node-removed"
  | "node-moved"
  | "node-resized"
  | "text-changed"
  | "text-style-changed"
  | "background-changed";

export interface LayoutDifference {
  readonly kind: LayoutDifferenceKind;
  readonly slideId?: string;
  readonly nodeId?: string;
  readonly message: string;
  readonly before?: unknown;
  readonly after?: unknown;
}

function flatten(
  nodes: readonly LayoutSnapshotNode[],
  output = new Map<string, LayoutSnapshotNode>(),
): Map<string, LayoutSnapshotNode> {
  for (const node of nodes) {
    if (output.has(node.id)) throw new Error(`Duplicate layout snapshot node id: ${node.id}`);
    output.set(node.id, node);
    flatten(node.children, output);
  }
  return output;
}

function frameMoved(before: Frame, after: Frame, tolerance: number): boolean {
  return Math.abs(before.x - after.x) > tolerance || Math.abs(before.y - after.y) > tolerance;
}

function frameResized(before: Frame, after: Frame, tolerance: number): boolean {
  return Math.abs(before.width - after.width) > tolerance || Math.abs(before.height - after.height) > tolerance;
}

export function diffLayoutSnapshots(
  before: LayoutSnapshot,
  after: LayoutSnapshot,
  options: { tolerance?: number } = {},
): LayoutDifference[] {
  const tolerance = options.tolerance ?? 0.5;
  const differences: LayoutDifference[] = [];
  const beforeSlides = new Map(before.slides.map((slide) => [slide.id, slide]));
  const afterSlides = new Map(after.slides.map((slide) => [slide.id, slide]));

  if (frameResized({ x: 0, y: 0, ...before.size }, { x: 0, y: 0, ...after.size }, tolerance)) {
    differences.push({ kind: "deck-resized", message: "Deck size changed.", before: before.size, after: after.size });
  }
  const oldSlideOrder = before.slides.filter((slide) => afterSlides.has(slide.id)).map((slide) => slide.id);
  const newSlideOrder = after.slides.filter((slide) => beforeSlides.has(slide.id)).map((slide) => slide.id);
  if (oldSlideOrder.some((id, index) => newSlideOrder[index] !== id)) {
    differences.push({
      kind: "slide-reordered",
      message: "Slide order changed.",
      before: oldSlideOrder,
      after: newSlideOrder,
    });
  }

  for (const [slideId, slide] of beforeSlides) {
    if (!afterSlides.has(slideId)) {
      differences.push({ kind: "slide-removed", slideId, message: `Slide ${slideId} was removed.`, before: slide });
    }
  }
  for (const [slideId, slide] of afterSlides) {
    const previous = beforeSlides.get(slideId);
    if (!previous) {
      differences.push({ kind: "slide-added", slideId, message: `Slide ${slideId} was added.`, after: slide });
      continue;
    }
    if (previous.background !== slide.background) {
      differences.push({
        kind: "background-changed",
        slideId,
        message: `Slide ${slideId} background changed.`,
        before: previous.background,
        after: slide.background,
      });
    }
    const oldNodes = flatten(previous.nodes);
    const newNodes = flatten(slide.nodes);
    const oldPaintOrder = [...oldNodes.keys()].filter((id) => newNodes.has(id));
    const newPaintOrder = [...newNodes.keys()].filter((id) => oldNodes.has(id));
    if (oldPaintOrder.some((id, index) => newPaintOrder[index] !== id)) {
      differences.push({
        kind: "node-reordered",
        slideId,
        message: `Paint order in slide ${slideId} changed.`,
        before: oldPaintOrder,
        after: newPaintOrder,
      });
    }
    for (const [nodeId, node] of oldNodes) {
      if (!newNodes.has(nodeId)) {
        differences.push({
          kind: "node-removed",
          slideId,
          nodeId,
          message: `Node ${nodeId} was removed.`,
          before: node,
        });
      }
    }
    for (const [nodeId, node] of newNodes) {
      const oldNode = oldNodes.get(nodeId);
      if (!oldNode) {
        differences.push({ kind: "node-added", slideId, nodeId, message: `Node ${nodeId} was added.`, after: node });
        continue;
      }
      if ((oldNode.zIndex ?? 0) !== (node.zIndex ?? 0)) {
        differences.push({
          kind: "node-reordered",
          slideId,
          nodeId,
          message: `Stacking order for ${nodeId} changed.`,
          before: oldNode.zIndex ?? 0,
          after: node.zIndex ?? 0,
        });
      }
      if (
        oldNode.text &&
        node.text &&
        (oldNode.text.overflowed !== node.text.overflowed || oldNode.text.truncated !== node.text.truncated)
      ) {
        differences.push({
          kind: "text-fit-changed",
          slideId,
          nodeId,
          message: `Text fit in ${nodeId} changed.`,
          before: { overflowed: oldNode.text.overflowed, truncated: oldNode.text.truncated },
          after: { overflowed: node.text.overflowed, truncated: node.text.truncated },
        });
      }
      if (frameMoved(oldNode.frame, node.frame, tolerance)) {
        differences.push({
          kind: "node-moved",
          slideId,
          nodeId,
          message: `Node ${nodeId} moved.`,
          before: { x: oldNode.frame.x, y: oldNode.frame.y },
          after: { x: node.frame.x, y: node.frame.y },
        });
      }
      if (frameResized(oldNode.frame, node.frame, tolerance)) {
        differences.push({
          kind: "node-resized",
          slideId,
          nodeId,
          message: `Node ${nodeId} changed size.`,
          before: { width: oldNode.frame.width, height: oldNode.frame.height },
          after: { width: node.frame.width, height: node.frame.height },
        });
      }
      if (
        oldNode.text?.value !== node.text?.value ||
        JSON.stringify(oldNode.text?.lines) !== JSON.stringify(node.text?.lines)
      ) {
        differences.push({
          kind: "text-changed",
          slideId,
          nodeId,
          message: `Text in ${nodeId} changed.`,
          before: oldNode.text?.value,
          after: node.text?.value,
        });
      }
      if (
        oldNode.text &&
        node.text &&
        (oldNode.text.fontFamily !== node.text.fontFamily ||
          Math.abs(oldNode.text.fontSize - node.text.fontSize) > tolerance)
      ) {
        differences.push({
          kind: "text-style-changed",
          slideId,
          nodeId,
          message: `Typography in ${nodeId} changed.`,
          before: { fontFamily: oldNode.text.fontFamily, fontSize: oldNode.text.fontSize },
          after: { fontFamily: node.text.fontFamily, fontSize: node.text.fontSize },
        });
      }
    }
  }
  return differences;
}

export function flattenLayoutNodes(nodes: readonly LayoutNode[]): LayoutNode[] {
  const output: LayoutNode[] = [];
  function visit(node: LayoutNode): void {
    output.push(node);
    for (const child of node.children) visit(child);
  }
  for (const node of nodes) visit(node);
  return output;
}

export function findLayoutNode(deck: LayoutDeck, id: string): { slideId: string; node: LayoutNode } | undefined {
  for (const slide of deck.slides) {
    const node = flattenLayoutNodes(slide.nodes).find((candidate) => candidate.id === id);
    if (node) return { slideId: slide.id, node };
  }
  return undefined;
}

function diagnosticFailure(label: string, diagnostics: readonly Diagnostic[]): Error {
  return new Error(`${label}:\n${diagnostics.map((diagnostic) => `- ${formatDiagnostic(diagnostic)}`).join("\n")}`);
}

export function assertNoErrors(result: Pick<CompileResult, "diagnostics">): void {
  const selected = result.diagnostics.filter((diagnostic) => diagnostic.severity === "error");
  if (selected.length > 0) throw diagnosticFailure(`Expected no errors, received ${selected.length}`, selected);
}

export function assertNoWarnings(result: Pick<CompileResult, "diagnostics">): void {
  const selected = result.diagnostics.filter((diagnostic) => diagnostic.severity === "warning");
  if (selected.length > 0) throw diagnosticFailure(`Expected no warnings, received ${selected.length}`, selected);
}

export function assertNoDiagnostics(result: Pick<CompileResult, "diagnostics">): void {
  if (result.diagnostics.length > 0) {
    throw diagnosticFailure(`Expected no diagnostics, received ${result.diagnostics.length}`, result.diagnostics);
  }
}

export function assertNoTextOverflow(deck: LayoutDeck): void {
  const overflowed = deck.slides.flatMap((slide) =>
    flattenLayoutNodes(slide.nodes)
      .filter((node) => node.text?.overflowed)
      .map((node) => ({ slideId: slide.id, node })),
  );
  if (overflowed.length > 0) {
    throw new Error(
      `Expected no text overflow; found ${overflowed.map(({ slideId, node }) => `${slideId}/${node.id}`).join(", ")}.`,
    );
  }
}
