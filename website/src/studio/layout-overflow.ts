import { presentationTargets } from "pptx-ui/studio-protocol";
import type { DeckSpec } from "@pptx-ui/core";
import type { StudioTarget } from "pptx-ui/studio-protocol";
import { frameOverflowsTarget, overlayRectAsFrame, type OverlayRect } from "./canvas-overlay";
import { isPlacedNode } from "./layout-mode";
import { nodeById } from "./selectors";

// Which explicitly placed nodes leave the slide, read from the compiler's
// layout snapshot or, before it arrives, from the preview overlay.

interface LayoutSnapshotNode {
  readonly id: string;
  readonly frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
  readonly children?: readonly LayoutSnapshotNode[];
}

interface LayoutSnapshotSlide {
  readonly id: string;
  readonly nodes: readonly LayoutSnapshotNode[];
}

export interface LayoutSnapshot {
  readonly slides?: readonly LayoutSnapshotSlide[];
}

function walkLayoutNodes(
  nodes: readonly LayoutSnapshotNode[] | undefined,
  visit: (node: LayoutSnapshotNode) => void,
): void {
  for (const node of nodes ?? []) {
    visit(node);
    walkLayoutNodes(node.children, visit);
  }
}

export function overflowingPlacedIdsFromLayout(
  document: DeckSpec,
  snapshot: LayoutSnapshot,
  target: StudioTarget,
): readonly string[] {
  const size = presentationTargets[target];
  const overflowing: string[] = [];
  for (const slide of snapshot.slides ?? []) {
    walkLayoutNodes(slide.nodes, (node) => {
      if (!isPlacedNode(nodeById(document, node.id))) return;
      if (frameOverflowsTarget(node.frame, size)) overflowing.push(node.id);
    });
  }
  return overflowing;
}

export function overflowingPlacedIdsFromOverlay(
  document: DeckSpec,
  rects: readonly OverlayRect[],
  slide: Pick<OverlayRect, "width" | "height">,
): readonly string[] {
  return rects.flatMap((rect) => {
    if (!isPlacedNode(nodeById(document, rect.id))) return [];
    return frameOverflowsTarget(overlayRectAsFrame(rect), slide) ? [rect.id] : [];
  });
}
