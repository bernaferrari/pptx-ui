export const SECTION_GAP_MIN = 8;
export const SECTION_GAP_MAX = 48;
export const SECTION_GAP_STEP = 2;
export const REORDER_DRAG_THRESHOLD = 4;
export const FREEFORM_SNAP_THRESHOLD = 4;
export const NUDGE_DISTANCE = 1;
export const NUDGE_DISTANCE_SHIFT = 10;
export const RESIZE_HIT_SLOP = 24;
export const FREEFORM_MIN_SIZE = 8;
export const STUDIO_INK = "#0A84FF";

export type GapOverlayChrome = "idle" | "visible";
export type InlineTextEditAction = "commit" | "cancel";
export type InlineTextEditDecision = { readonly kind: "commit"; readonly text: string } | { readonly kind: "noop" };
export type MeasureKind = "gap" | "padding";
export type MeasureAxis = "x" | "y";
export type PaddingEdge = "top" | "right" | "bottom" | "left";
export type ResizeHandleAnchor = "n" | "ne" | "e" | "se" | "s" | "sw" | "w" | "nw";

export interface GapOverlayInteraction {
  readonly hover: boolean;
  readonly focus: boolean;
  readonly dragging: boolean;
}

export interface OverlayRect {
  readonly id: string;
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

export interface OverlayNodeStyle {
  readonly gap?: number;
  readonly columnGap?: number;
  readonly rowGap?: number;
  readonly padding?: unknown;
  readonly position?: string;
  readonly left?: number;
  readonly top?: number;
  readonly width?: number;
  readonly height?: number;
}

export interface FreeformBox {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

export interface SnapGuide {
  readonly axis: MeasureAxis;
  readonly position: number;
}

export interface PersistContext {
  readonly nodeId: string;
  readonly nodeType?: string;
  readonly patternRole?: string;
  readonly position?: string;
  readonly slideHasMetricGrid?: boolean;
}

export interface FreeformPersistContext extends PersistContext {}

export interface MeasurePersistContext {
  readonly nodeId: string;
  readonly kind: MeasureKind;
  readonly nodeType?: string;
  readonly patternRole?: string;
  readonly slideHasMetricGrid?: boolean;
}

export interface MeasureSpec {
  readonly key: string;
  readonly kind: MeasureKind;
  readonly axis: MeasureAxis;
  readonly targetId: string;
  readonly edge?: PaddingEdge;
  readonly value: number;
  readonly beforeId?: string;
  readonly afterId?: string;
}

export interface StudioPreviewOverlayOptions {
  readonly iframe: HTMLIFrameElement;
  readonly iframeDocument: Document;
  readonly slideId: string;
  readonly sectionGap: number;
  readonly selectedNodeId?: string;
  readonly onSelectNode: (nodeId: string) => void;
  readonly onReorderNode: (sourceNodeId: string, targetNodeId: string) => void;
  readonly onSectionGapChange: (gap: number) => void;
  readonly onSetStyle: (nodeId: string, style: Readonly<Record<string, unknown>>) => void;
  readonly onSetText: (nodeId: string, text: string) => void;
  readonly readStyle?: (nodeId: string) => OverlayNodeStyle | undefined;
  readonly persistMeasure?: (nodeId: string, kind: MeasureKind) => boolean;
  readonly persistFreeform?: (nodeId: string) => boolean;
  readonly readParentId?: (nodeId: string) => string | undefined;
  readonly semanticCanvas?: boolean;
}

export interface StudioPreviewOverlay {
  readonly style: HTMLStyleElement;
  readonly disconnect: () => void;
  readonly setSelectedNodeId: (nodeId?: string) => void;
  readonly sync: (next: Pick<StudioPreviewOverlayOptions, "sectionGap" | "slideId" | "selectedNodeId">) => void;
  readonly hasActiveTextEdit: () => boolean;
  readonly cancelTextEdit: () => void;
}

export function clampSectionGap(value: number): number {
  const snapped = Math.round(value / SECTION_GAP_STEP) * SECTION_GAP_STEP;
  return Math.max(SECTION_GAP_MIN, Math.min(SECTION_GAP_MAX, snapped));
}

export function snapEvenSpacing(value: number): number {
  return Math.max(0, Math.round(value / SECTION_GAP_STEP) * SECTION_GAP_STEP);
}

export function sectionGapFromPointerDelta(currentGap: number, delta: number): number {
  return clampSectionGap(currentGap + delta);
}

export function sectionGapPreviewDelta(currentGap: number, nextGap: number): number {
  return clampSectionGap(nextGap) - currentGap;
}

export function clientToSlide(client: number, origin: number, scale: number): number {
  return (client - origin) * scale;
}

export function pointerClientInIframe(
  event: { readonly clientX: number; readonly clientY: number; readonly view?: Window | null },
  iframe: HTMLIFrameElement,
): { readonly x: number; readonly y: number } {
  const iframeWindow = iframe.contentWindow;
  if (iframeWindow && event.view && event.view !== iframeWindow) {
    const frame = iframe.getBoundingClientRect();
    return { x: event.clientX - frame.left, y: event.clientY - frame.top };
  }
  return { x: event.clientX, y: event.clientY };
}

export function nodesInSemanticGroup(hostId: string, elements: readonly HTMLElement[]): HTMLElement[] {
  return elements.filter((element) => {
    const id = element.dataset.nodeId;
    return id === hostId || Boolean(id?.startsWith(`${hostId}--`));
  });
}

export function nodesInMetricCard(cardId: string, elements: readonly HTMLElement[]): HTMLElement[] {
  return nodesInSemanticGroup(cardId, elements);
}

export function gapOverlayChrome(interaction: GapOverlayInteraction): GapOverlayChrome {
  return interaction.hover || interaction.focus || interaction.dragging ? "visible" : "idle";
}

export function setGapOverlayChrome(handle: HTMLElement, interaction: GapOverlayInteraction): void {
  const visible = gapOverlayChrome(interaction) === "visible";
  if (interaction.hover) handle.setAttribute("data-hover", "true");
  else handle.removeAttribute("data-hover");
  if (interaction.focus) handle.setAttribute("data-focus", "true");
  else handle.removeAttribute("data-focus");
  if (interaction.dragging) handle.setAttribute("data-dragging", "true");
  else handle.removeAttribute("data-dragging");
  if (visible) handle.setAttribute("data-gap-chrome", "true");
  else handle.removeAttribute("data-gap-chrome");
  const band = handle.querySelector<HTMLElement>(".pptx-ui-gap-band");
  const label = handle.querySelector<HTMLElement>(".pptx-ui-gap-label");
  if (band) band.hidden = !visible;
  if (label) label.hidden = !visible;
}

export function decideInlineTextEdit(
  original: string,
  draft: string,
  action: InlineTextEditAction,
): InlineTextEditDecision {
  if (action === "cancel") return { kind: "noop" };
  const next = draft.replaceAll("\r\n", "\n").trim();
  if (next === original) return { kind: "noop" };
  return { kind: "commit", text: next };
}

export function metricContextId(nodeId: string): string | undefined {
  return /^(.*--metric-[A-Za-z0-9][A-Za-z0-9_-]*)--(?:accent|value|label|detail)$/u.exec(nodeId)?.[1];
}

export function isMetricCardNodeId(nodeId: string): boolean {
  return (
    /--metric-(?!grid$)[A-Za-z0-9][A-Za-z0-9_-]*$/u.test(nodeId) && !/--(?:accent|value|label|detail)$/u.test(nodeId)
  );
}

export function metricCardIdFromHit(hitId: string | undefined, cardIds: readonly string[]): string | undefined {
  if (hitId && isMetricCardNodeId(hitId) && cardIds.includes(hitId)) return hitId;
  const context = hitId ? metricContextId(hitId) : undefined;
  if (context && cardIds.includes(context)) return context;
  return undefined;
}

export function resolvePlaceableHostId(
  hitId: string | undefined,
  presentIds: readonly string[],
  slideId: string,
): string | undefined {
  if (!hitId) return undefined;
  const card = metricCardIdFromHit(
    hitId,
    presentIds.filter((id) => isMetricCardNodeId(id)),
  );
  if (card) return card;
  let host = hitId;
  let cut = host.lastIndexOf("--");
  while (cut > 0) {
    const parent = host.slice(0, cut);
    if (
      parent === slideId ||
      isComposedAutoLayoutId(parent) ||
      isMetricCardNodeId(parent) ||
      !presentIds.includes(parent)
    ) {
      break;
    }
    host = parent;
    cut = host.lastIndexOf("--");
  }
  return host;
}

export function metricCardIdAtClientPoint(
  clientX: number,
  clientY: number,
  cards: readonly {
    readonly id: string;
    readonly left: number;
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
  }[],
): string | undefined {
  const hits = cards
    .filter((card) => clientX >= card.left && clientX <= card.right && clientY >= card.top && clientY <= card.bottom)
    .sort(
      (left, right) =>
        (left.right - left.left) * (left.bottom - left.top) - (right.right - right.left) * (right.bottom - right.top),
    );
  return hits[0]?.id;
}

export function measureWriteSurvivesTargetCompose(context: MeasurePersistContext): boolean {
  if (/(?:^|--)header$/.test(context.nodeId)) return false;
  if (context.nodeType === "slide" && context.kind === "gap") return true;
  if (context.nodeType === "slide" && context.kind === "padding") return !context.slideHasMetricGrid;
  if (!context.slideHasMetricGrid) return true;
  if (context.patternRole?.startsWith("pptx-ui.pattern/")) return false;
  if (/--metrics--layout-/.test(context.nodeId) || /--metrics-row-\d+--layout-/.test(context.nodeId)) return false;
  if (isMetricCardNodeId(context.nodeId)) return false;
  return true;
}

export function isComposedAutoLayoutId(nodeId: string): boolean {
  return /--metrics--layout-/.test(nodeId) || /--metrics-row-\d+--layout-/.test(nodeId);
}

export function isTargetOnlyLayoutId(nodeId: string): boolean {
  return /--metrics--layout-(?:standard|portrait)$/u.test(nodeId) || /--metrics-row-\d+--layout-/u.test(nodeId);
}

export function isDurableMetricGridLayoutId(nodeId: string): boolean {
  return nodeId.endsWith("--metrics--layout-wide");
}

export function survivesCompose(
  verb: "place" | "return-to-flow" | "set-gap" | "set-padding" | "reorder" | "set-text",
  context: PersistContext & { readonly kind?: MeasureKind },
): boolean {
  if (verb === "set-gap") {
    return measureWriteSurvivesTargetCompose({ ...context, kind: "gap" });
  }
  if (verb === "set-padding") {
    return measureWriteSurvivesTargetCompose({ ...context, kind: "padding" });
  }
  if (verb === "reorder" || verb === "set-text") {
    if (context.nodeType === "slide") return false;
    if (isTargetOnlyLayoutId(context.nodeId)) return false;
    return true;
  }
  if (context.nodeType === "slide") return false;
  if (context.patternRole?.startsWith("pptx-ui.pattern/")) return false;
  if (isTargetOnlyLayoutId(context.nodeId)) return false;
  if (verb === "return-to-flow") return context.position === "absolute";
  return context.position === "absolute";
}

export function freeformWriteSurvivesTargetCompose(context: FreeformPersistContext): boolean {
  return survivesCompose("place", context);
}

export function stylePatchForFreeform(box: FreeformBox): Readonly<Record<string, unknown>> {
  const next = roundFreeformBox(box);
  return {
    position: "absolute",
    left: next.left,
    top: next.top,
    width: next.width,
    height: next.height,
    flexGrow: 0,
    flexShrink: 0,
    allowOverlap: true,
  };
}

export function frameOverflowsTarget(
  frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number },
  target: { readonly width: number; readonly height: number },
): boolean {
  return frame.x < 0 || frame.y < 0 || frame.x + frame.width > target.width || frame.y + frame.height > target.height;
}

export function overlayRectAsFrame(rect: OverlayRect): {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
} {
  return { x: rect.left, y: rect.top, width: rect.width, height: rect.height };
}

export function roundFreeformBox(box: FreeformBox): FreeformBox {
  return {
    left: Math.round(box.left),
    top: Math.round(box.top),
    width: Math.max(FREEFORM_MIN_SIZE, Math.round(box.width)),
    height: Math.max(FREEFORM_MIN_SIZE, Math.round(box.height)),
  };
}

export function parentRelativeBox(box: FreeformBox, parent?: Pick<FreeformBox, "left" | "top">): FreeformBox {
  return {
    left: box.left - (parent?.left ?? 0),
    top: box.top - (parent?.top ?? 0),
    width: box.width,
    height: box.height,
  };
}

export function documentParentOrigin(
  nodeId: string,
  slideId: string,
  readParentId: ((id: string) => string | undefined) | undefined,
  nodes: readonly OverlayRect[],
): Pick<FreeformBox, "left" | "top"> | undefined {
  const seen = new Set<string>();
  let current = readParentId?.(nodeId);
  while (current && current !== slideId && !seen.has(current)) {
    seen.add(current);
    const parent = nodes.find((node) => node.id === current);
    if (parent) return { left: parent.left, top: parent.top };
    current = readParentId?.(current);
  }
  return undefined;
}

export function resizeHitInset(slideScaleX: number, slop = RESIZE_HIT_SLOP, painted = 7): number {
  return Math.max(0, Math.ceil((slop * slideScaleX - painted) / 2));
}

export function snapThresholdInSlide(slideScale: number, threshold = FREEFORM_SNAP_THRESHOLD): number {
  return threshold * (Number.isFinite(slideScale) && slideScale > 0 ? slideScale : 1);
}

export function slidePointFromClient(
  clientX: number,
  clientY: number,
  scale: { readonly x: number; readonly y: number; readonly bounds: Pick<DOMRect, "left" | "top"> },
): { readonly x: number; readonly y: number } {
  return {
    x: clientToSlide(clientX, scale.bounds.left, scale.x),
    y: clientToSlide(clientY, scale.bounds.top, scale.y),
  };
}

export function resizeAnchorsForBox(box: FreeformBox): readonly ResizeHandleAnchor[] {
  return box.width >= 24 && box.height >= 24 ? ["n", "ne", "e", "se", "s", "sw", "w", "nw"] : ["ne", "se", "sw", "nw"];
}

export function resizeBoxByAnchor(
  box: FreeformBox,
  anchor: ResizeHandleAnchor,
  dx: number,
  dy: number,
  minSize = FREEFORM_MIN_SIZE,
): FreeformBox {
  const right = box.left + box.width;
  const bottom = box.top + box.height;
  const nextLeft = anchor.includes("w") ? Math.min(right - minSize, box.left + dx) : box.left;
  const nextTop = anchor.includes("n") ? Math.min(bottom - minSize, box.top + dy) : box.top;
  const nextRight = anchor.includes("e") ? Math.max(box.left + minSize, right + dx) : right;
  const nextBottom = anchor.includes("s") ? Math.max(box.top + minSize, bottom + dy) : bottom;
  return {
    left: nextLeft,
    top: nextTop,
    width: nextRight - nextLeft,
    height: nextBottom - nextTop,
  };
}

export function snapAxisValue(
  value: number,
  targets: readonly number[],
  threshold = FREEFORM_SNAP_THRESHOLD,
): { readonly value: number; readonly guide?: number } {
  let best: { readonly value: number; readonly guide: number; readonly dist: number } | undefined;
  for (const target of targets) {
    const dist = Math.abs(value - target);
    if (dist <= threshold && (!best || dist < best.dist)) best = { value: target, guide: target, dist };
  }
  return best ?? { value };
}

export function snapFreeformBox(
  box: FreeformBox,
  candidates: readonly FreeformBox[],
  slide: Pick<FreeformBox, "width" | "height">,
  threshold = FREEFORM_SNAP_THRESHOLD,
): { readonly box: FreeformBox; readonly guides: readonly SnapGuide[] } {
  const xs = [0, slide.width / 2, slide.width];
  const ys = [0, slide.height / 2, slide.height];
  for (const candidate of candidates) {
    xs.push(candidate.left, candidate.left + candidate.width / 2, overlayRectRight(candidate));
    ys.push(candidate.top, candidate.top + candidate.height / 2, overlayRectBottom(candidate));
  }
  const leftSnap = snapAxisValue(box.left, xs, threshold);
  const rightSnap = snapAxisValue(overlayRectRight(box), xs, threshold);
  const centerXSnap = snapAxisValue(box.left + box.width / 2, xs, threshold);
  const topSnap = snapAxisValue(box.top, ys, threshold);
  const bottomSnap = snapAxisValue(overlayRectBottom(box), ys, threshold);
  const centerYSnap = snapAxisValue(box.top + box.height / 2, ys, threshold);
  let left = box.left;
  let top = box.top;
  const guides: SnapGuide[] = [];
  if (leftSnap.guide !== undefined) {
    left = leftSnap.value;
    guides.push({ axis: "x", position: leftSnap.guide });
  } else if (rightSnap.guide !== undefined) {
    left = rightSnap.value - box.width;
    guides.push({ axis: "x", position: rightSnap.guide });
  } else if (centerXSnap.guide !== undefined) {
    left = centerXSnap.value - box.width / 2;
    guides.push({ axis: "x", position: centerXSnap.guide });
  }
  if (topSnap.guide !== undefined) {
    top = topSnap.value;
    guides.push({ axis: "y", position: topSnap.guide });
  } else if (bottomSnap.guide !== undefined) {
    top = bottomSnap.value - box.height;
    guides.push({ axis: "y", position: bottomSnap.guide });
  } else if (centerYSnap.guide !== undefined) {
    top = centerYSnap.value - box.height / 2;
    guides.push({ axis: "y", position: centerYSnap.guide });
  }
  return { box: { ...box, left, top }, guides };
}

export function snapResizeBox(
  box: FreeformBox,
  anchor: ResizeHandleAnchor,
  candidates: readonly FreeformBox[],
  slide: Pick<FreeformBox, "width" | "height">,
  threshold = FREEFORM_SNAP_THRESHOLD,
): { readonly box: FreeformBox; readonly guides: readonly SnapGuide[] } {
  const xs = [0, slide.width / 2, slide.width];
  const ys = [0, slide.height / 2, slide.height];
  for (const candidate of candidates) {
    xs.push(candidate.left, candidate.left + candidate.width / 2, overlayRectRight(candidate));
    ys.push(candidate.top, candidate.top + candidate.height / 2, overlayRectBottom(candidate));
  }
  let left = box.left;
  let top = box.top;
  let width = box.width;
  let height = box.height;
  const guides: SnapGuide[] = [];
  if (anchor.includes("w")) {
    const snap = snapAxisValue(left, xs, threshold);
    if (snap.guide !== undefined) {
      const nextWidth = overlayRectRight(box) - snap.value;
      if (nextWidth >= FREEFORM_MIN_SIZE) {
        width = nextWidth;
        left = snap.value;
        guides.push({ axis: "x", position: snap.guide });
      }
    }
  } else if (anchor.includes("e")) {
    const snap = snapAxisValue(overlayRectRight(box), xs, threshold);
    if (snap.guide !== undefined) {
      const nextWidth = snap.value - left;
      if (nextWidth >= FREEFORM_MIN_SIZE) {
        width = nextWidth;
        guides.push({ axis: "x", position: snap.guide });
      }
    }
  }
  if (anchor.includes("n")) {
    const snap = snapAxisValue(top, ys, threshold);
    if (snap.guide !== undefined) {
      const nextHeight = overlayRectBottom(box) - snap.value;
      if (nextHeight >= FREEFORM_MIN_SIZE) {
        height = nextHeight;
        top = snap.value;
        guides.push({ axis: "y", position: snap.guide });
      }
    }
  } else if (anchor.includes("s")) {
    const snap = snapAxisValue(overlayRectBottom(box), ys, threshold);
    if (snap.guide !== undefined) {
      const nextHeight = snap.value - top;
      if (nextHeight >= FREEFORM_MIN_SIZE) {
        height = nextHeight;
        guides.push({ axis: "y", position: snap.guide });
      }
    }
  }
  return { box: { left, top, width, height }, guides };
}

export function resizeNudgeDelta(
  anchor: ResizeHandleAnchor,
  key: string,
  shiftKey: boolean,
): { readonly dx: number; readonly dy: number } | undefined {
  const step = shiftKey ? NUDGE_DISTANCE_SHIFT : NUDGE_DISTANCE;
  let dx = 0;
  let dy = 0;
  if (key === "ArrowRight") dx = step;
  else if (key === "ArrowLeft") dx = -step;
  else if (key === "ArrowDown") dy = step;
  else if (key === "ArrowUp") dy = -step;
  else return undefined;
  if (!anchor.includes("e") && !anchor.includes("w")) dx = 0;
  if (!anchor.includes("n") && !anchor.includes("s")) dy = 0;
  if (dx === 0 && dy === 0) return undefined;
  return { dx, dy };
}

export function resizeAnchorLabel(anchor: ResizeHandleAnchor): string {
  const labels: Readonly<Record<ResizeHandleAnchor, string>> = {
    n: "top",
    ne: "top-right",
    e: "right",
    se: "bottom-right",
    s: "bottom",
    sw: "bottom-left",
    w: "left",
    nw: "top-left",
  };
  return labels[anchor];
}

export function keyboardNudgeDelta(
  key: string,
  shiftKey: boolean,
): { readonly dx: number; readonly dy: number } | undefined {
  const step = shiftKey ? NUDGE_DISTANCE_SHIFT : NUDGE_DISTANCE;
  if (key === "ArrowLeft") return { dx: -step, dy: 0 };
  if (key === "ArrowRight") return { dx: step, dy: 0 };
  if (key === "ArrowUp") return { dx: 0, dy: -step };
  if (key === "ArrowDown") return { dx: 0, dy: step };
  return undefined;
}

export function passedReorderThreshold(dx: number, dy: number): boolean {
  return dx * dx + dy * dy >= REORDER_DRAG_THRESHOLD * REORDER_DRAG_THRESHOLD;
}

export function overlayRectRight(rect: Pick<OverlayRect, "left" | "width">): number {
  return rect.left + rect.width;
}

export function overlayRectBottom(rect: Pick<OverlayRect, "top" | "height">): number {
  return rect.top + rect.height;
}

export function rectContains(outer: OverlayRect, inner: OverlayRect, slop = 1): boolean {
  return (
    inner.left >= outer.left - slop &&
    inner.top >= outer.top - slop &&
    overlayRectRight(inner) <= overlayRectRight(outer) + slop &&
    overlayRectBottom(inner) <= overlayRectBottom(outer) + slop
  );
}

export function directContainedChildren(parent: OverlayRect, nodes: readonly OverlayRect[]): OverlayRect[] {
  const inside = nodes.filter(
    (node) => node.id !== parent.id && node.width > 0 && node.height > 0 && rectContains(parent, node),
  );
  return inside.filter((node) => !inside.some((other) => other.id !== node.id && rectContains(other, node)));
}

export function smallestContainingParent(node: OverlayRect, nodes: readonly OverlayRect[]): OverlayRect | undefined {
  let parent: OverlayRect | undefined;
  for (const candidate of nodes) {
    if (candidate.id === node.id || candidate.width <= 0 || candidate.height <= 0) continue;
    if (!rectContains(candidate, node)) continue;
    if (!parent || candidate.width * candidate.height < parent.width * parent.height) parent = candidate;
  }
  return parent;
}

export function inferLayoutAxis(rects: readonly OverlayRect[]): MeasureAxis | undefined {
  if (rects.length < 2) return undefined;
  const dx = Math.max(...rects.map((rect) => rect.left)) - Math.min(...rects.map((rect) => rect.left));
  const dy = Math.max(...rects.map((rect) => rect.top)) - Math.min(...rects.map((rect) => rect.top));
  if (dx < 2 && dy < 2) return undefined;
  return dx >= dy ? "x" : "y";
}

function sortAlongAxis(rects: readonly OverlayRect[], axis: MeasureAxis): OverlayRect[] {
  return [...rects].sort((left, right) => (axis === "x" ? left.left - right.left : left.top - right.top));
}

export function startAlong(rect: OverlayRect, axis: MeasureAxis): number {
  return axis === "x" ? rect.left : rect.top;
}

export function endAlong(rect: OverlayRect, axis: MeasureAxis): number {
  return axis === "x" ? overlayRectRight(rect) : overlayRectBottom(rect);
}

export function centerAlong(rect: OverlayRect, axis: MeasureAxis): number {
  return startAlong(rect, axis) + (axis === "x" ? rect.width : rect.height) / 2;
}

export function resolveOverlayPadding(value: unknown): { top: number; right: number; bottom: number; left: number } {
  if (typeof value === "number" && Number.isFinite(value)) {
    return { top: value, right: value, bottom: value, left: value };
  }
  if (Array.isArray(value)) {
    const numbers = value.map((item) => (typeof item === "number" && Number.isFinite(item) ? item : 0));
    if (numbers.length === 2)
      return { top: numbers[0] ?? 0, right: numbers[1] ?? 0, bottom: numbers[0] ?? 0, left: numbers[1] ?? 0 };
    if (numbers.length >= 4)
      return { top: numbers[0] ?? 0, right: numbers[1] ?? 0, bottom: numbers[2] ?? 0, left: numbers[3] ?? 0 };
  }
  return { top: 0, right: 0, bottom: 0, left: 0 };
}

export function stylePatchForMeasure(
  kind: MeasureKind,
  value: number,
  edge?: PaddingEdge,
  currentPadding?: unknown,
): Readonly<Record<string, number | readonly [number, number, number, number]>> {
  const next = snapEvenSpacing(value);
  if (kind === "gap") return { gap: next };
  const padding = resolveOverlayPadding(currentPadding);
  const resolvedEdge = edge ?? "top";
  return {
    padding: [
      resolvedEdge === "top" ? next : padding.top,
      resolvedEdge === "right" ? next : padding.right,
      resolvedEdge === "bottom" ? next : padding.bottom,
      resolvedEdge === "left" ? next : padding.left,
    ],
  };
}

export function siblingGapMeasures(
  parent: OverlayRect,
  children: readonly OverlayRect[],
  axis: MeasureAxis,
): MeasureSpec[] {
  const ordered = sortAlongAxis(children, axis);
  const measures: MeasureSpec[] = [];
  for (let index = 0; index < ordered.length - 1; index += 1) {
    const before = ordered[index];
    const after = ordered[index + 1];
    if (!before || !after) continue;
    const size = startAlong(after, axis) - endAlong(before, axis);
    if (size < 1) continue;
    measures.push({
      key: `gap:${parent.id}:${before.id}:${after.id}`,
      kind: "gap",
      axis,
      targetId: parent.id,
      value: snapEvenSpacing(size),
      beforeId: before.id,
      afterId: after.id,
    });
  }
  return measures;
}

export function paddingMeasures(
  parent: OverlayRect,
  children: readonly OverlayRect[],
  authored?: OverlayNodeStyle,
): MeasureSpec[] {
  if (children.length === 0) return [];
  const measured = {
    top: Math.min(...children.map((child) => child.top)) - parent.top,
    right: overlayRectRight(parent) - Math.max(...children.map((child) => overlayRectRight(child))),
    bottom: overlayRectBottom(parent) - Math.max(...children.map((child) => overlayRectBottom(child))),
    left: Math.min(...children.map((child) => child.left)) - parent.left,
  };
  const padding = authored?.padding === undefined ? measured : resolveOverlayPadding(authored.padding);
  const edges: readonly PaddingEdge[] = ["top", "right", "bottom", "left"];
  return edges.flatMap((edge) => {
    const value = padding[edge];
    if (value < 1 && measured[edge] < 1) return [];
    return [
      {
        key: `padding:${parent.id}:${edge}`,
        kind: "padding" as const,
        axis: edge === "left" || edge === "right" ? ("x" as const) : ("y" as const),
        targetId: parent.id,
        edge,
        value: snapEvenSpacing(value > 0 ? value : measured[edge]),
      },
    ];
  });
}

function isSectionGapPair(slideId: string, beforeId: string | undefined, afterId: string | undefined): boolean {
  return beforeId === `${slideId}--header` && Boolean(afterId?.startsWith(`${slideId}--metrics--layout-`));
}

export function measuresForSelection(
  selectedId: string | undefined,
  nodes: readonly OverlayRect[],
  slideId: string,
  readStyle?: (nodeId: string) => OverlayNodeStyle | undefined,
  persistMeasure?: (nodeId: string, kind: MeasureKind) => boolean,
): MeasureSpec[] {
  if (!selectedId) return [];
  const selected = nodes.find((node) => node.id === selectedId);
  if (!selected) return [];
  const collected: MeasureSpec[] = [];
  const addContainer = (container: OverlayRect) => {
    const children = directContainedChildren(container, nodes);
    const axis = inferLayoutAxis(children);
    if (axis) {
      for (const measure of siblingGapMeasures(container, children, axis)) {
        if (isSectionGapPair(slideId, measure.beforeId, measure.afterId)) continue;
        collected.push(measure);
      }
    }
    collected.push(...paddingMeasures(container, children, readStyle?.(container.id)));
  };
  addContainer(selected);
  const parent = smallestContainingParent(selected, nodes);
  if (parent && parent.id !== selected.id) addContainer(parent);
  const unique = new Map<string, MeasureSpec>();
  for (const measure of collected) {
    if (persistMeasure && !persistMeasure(measure.targetId, measure.kind)) continue;
    unique.set(measure.key, measure);
  }
  return [...unique.values()];
}

export function reorderDropTargetIndex(
  sourceIndex: number,
  centers: readonly number[],
  pointer: number,
): number | undefined {
  let best: number | undefined;
  let bestDist = Infinity;
  for (let index = 0; index < centers.length; index += 1) {
    if (index === sourceIndex) continue;
    const dist = Math.abs((centers[index] ?? 0) - pointer);
    if (dist < bestDist) {
      bestDist = dist;
      best = index;
    }
  }
  return best;
}

export function reorderShiftDeltas(
  sourceIndex: number,
  dropIndex: number,
  sizes: readonly number[],
  gap: number,
): readonly number[] {
  const span = (sizes[sourceIndex] ?? 0) + gap;
  return sizes.map((_, index) => {
    if (index === sourceIndex) return 0;
    if (sourceIndex < dropIndex && index > sourceIndex && index <= dropIndex) return -span;
    if (sourceIndex > dropIndex && index >= dropIndex && index < sourceIndex) return span;
    return 0;
  });
}

export function reorderPreviewDelta(
  sourceIndex: number,
  pointer: number,
  startPointer: number,
  centers: readonly number[],
  sizes: readonly number[],
  gap: number,
): { readonly sourceDelta: number; readonly dropIndex: number | undefined; readonly shifts: readonly number[] } {
  const dropIndex = reorderDropTargetIndex(sourceIndex, centers, pointer);
  return {
    sourceDelta: pointer - startPointer,
    dropIndex,
    shifts: dropIndex === undefined ? sizes.map(() => 0) : reorderShiftDeltas(sourceIndex, dropIndex, sizes, gap),
  };
}
