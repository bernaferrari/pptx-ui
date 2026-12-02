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

function startAlong(rect: OverlayRect, axis: MeasureAxis): number {
  return axis === "x" ? rect.left : rect.top;
}

function endAlong(rect: OverlayRect, axis: MeasureAxis): number {
  return axis === "x" ? overlayRectRight(rect) : overlayRectBottom(rect);
}

function centerAlong(rect: OverlayRect, axis: MeasureAxis): number {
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

export const STUDIO_PREVIEW_OVERLAY_CSS = `
  html, body { width: 100% !important; height: 100% !important; min-height: 0 !important; overflow: hidden !important; background: transparent !important; }
  body > .toolbar { display: none !important; }
  body > main { display: grid !important; width: 100% !important; height: 100% !important; min-height: 0 !important; place-items: stretch !important; padding: 0 !important; background: transparent !important; }
  .slide-card { width: 100% !important; max-width: none !important; height: 100% !important; }
  .slide-card[hidden], .slide-card > header { display: none !important; }
  .slide-frame { width: 100% !important; height: 100% !important; border: 0 !important; border-radius: 0 !important; box-shadow: none !important; }
  .slide { top: 50% !important; left: 50% !important; outline: 0 !important; transform: translate(-50%, -50%) scale(var(--pptx-ui-studio-scale, 1)) !important; transform-origin: center !important; }
  [data-node-id] { cursor: pointer; }
  html[data-pptx-ui-semantic-canvas="true"] [data-node-type="text"],
  html[data-pptx-ui-semantic-canvas="true"] [data-node-type="text"] * { cursor: text; }
  [data-pptx-ui-studio-context="true"] {
    outline: 1px solid rgba(10, 132, 255, .38) !important;
    outline-offset: 0 !important;
  }
  [data-pptx-ui-studio-selected="true"] {
    outline: 1px solid ${STUDIO_INK} !important;
    outline-offset: 0 !important;
  }
  [data-pptx-ui-studio-drop-target="true"] {
    outline: 1px solid ${STUDIO_INK} !important;
    outline-offset: 0 !important;
  }
  html[data-pptx-ui-semantic-canvas="true"] [data-pptx-ui-studio-reorder="true"] { cursor: grab; }
  html[data-pptx-ui-semantic-canvas="true"] [data-pptx-ui-studio-reorder="true"]:active { cursor: grabbing; }
  [data-pptx-ui-studio-lift="true"] {
    z-index: 24 !important;
  }
  [data-pptx-ui-studio-dragging="true"] {
    z-index: 24 !important;
    box-shadow: 0 10px 24px rgba(15, 23, 42, .14) !important;
  }
  [data-pptx-ui-studio-editing="true"],
  [data-pptx-ui-studio-editing="true"] * {
    cursor: text !important;
    user-select: text !important;
    -webkit-user-select: text !important;
  }
  [data-node-type="text"][data-pptx-ui-studio-editing="true"] { outline: none !important; }
  [data-node-type="text"][data-pptx-ui-studio-editing="true"] > span:first-child {
    background: transparent;
    box-shadow: none;
    caret-color: ${STUDIO_INK};
  }
  [data-pptx-ui-studio-editing="true"] ::selection {
    background: rgba(10, 132, 255, .22);
    color: inherit;
  }
  .pptx-ui-drop-indicator {
    position: absolute !important;
    z-index: 26 !important;
    border-radius: 999px !important;
    background: ${STUDIO_INK} !important;
    pointer-events: none !important;
  }
  .pptx-ui-drop-indicator[data-axis="x"] { top: 8px !important; bottom: 8px !important; width: 2px !important; }
  .pptx-ui-drop-indicator[data-axis="x"][data-edge="start"] { left: -2px !important; }
  .pptx-ui-drop-indicator[data-axis="x"][data-edge="end"] { right: -2px !important; }
  .pptx-ui-drop-indicator[data-axis="y"] { right: 8px !important; left: 8px !important; height: 2px !important; }
  .pptx-ui-drop-indicator[data-axis="y"][data-edge="start"] { top: -2px !important; }
  .pptx-ui-drop-indicator[data-axis="y"][data-edge="end"] { bottom: -2px !important; }
  .pptx-ui-gap-handle {
    position: absolute !important;
    z-index: 28 !important;
    display: grid !important;
    min-width: 44px !important;
    min-height: 24px !important;
    height: max(24px, var(--pptx-ui-gap-hit-height, 8px)) !important;
    place-items: center !important;
    transform: translateY(-50%) translateY(var(--pptx-ui-gap-center-drag, 0px)) !important;
    border: 0 !important;
    padding: 0 !important;
    background: transparent !important;
    outline: none !important;
    cursor: ns-resize !important;
    touch-action: none !important;
    user-select: none !important;
  }
  .pptx-ui-gap-handle::before {
    content: "";
    position: absolute;
    left: 0;
    right: 0;
    top: 50%;
    height: 44px;
    transform: translateY(-50%);
    pointer-events: auto;
  }
  .pptx-ui-gap-handle[data-axis="x"] {
    width: max(24px, var(--pptx-ui-gap-hit-height, 8px)) !important;
    min-width: 24px !important;
    height: auto !important;
    min-height: 44px !important;
    transform: translateX(-50%) translateX(var(--pptx-ui-gap-center-drag, 0px)) !important;
    cursor: ew-resize !important;
  }
  .pptx-ui-gap-handle[data-axis="x"]::before {
    left: 50%;
    right: auto;
    top: 0;
    bottom: 0;
    width: 44px;
    height: auto;
    transform: translateX(-50%);
  }
  .pptx-ui-gap-handle:focus-visible {
    box-shadow: 0 0 0 2px rgba(10, 132, 255, .28);
  }
  .pptx-ui-gap-band {
    position: absolute !important;
    inset: 0 !important;
    background: rgba(10, 132, 255, .16) !important;
    pointer-events: none !important;
  }
  .pptx-ui-gap-label {
    position: relative !important;
    z-index: 1 !important;
    display: grid;
    min-width: 2ch !important;
    min-height: 16px !important;
    place-items: center !important;
    border-radius: 3px !important;
    padding: 2px 5px !important;
    color: #fff !important;
    background: ${STUDIO_INK} !important;
    font: 500 11px/1 -apple-system, BlinkMacSystemFont, "SF Pro Text", "Segoe UI", sans-serif !important;
    font-variant-numeric: tabular-nums !important;
    font-feature-settings: "tnum" 1 !important;
    letter-spacing: 0 !important;
    pointer-events: none !important;
  }
  .pptx-ui-gap-band[hidden],
  .pptx-ui-gap-label[hidden] {
    display: none !important;
  }
  .pptx-ui-resize-handle {
    position: absolute !important;
    z-index: 30 !important;
    width: 7px !important;
    height: 7px !important;
    box-sizing: border-box !important;
    margin: 0 !important;
    padding: 0 !important;
    border: 1px solid ${STUDIO_INK} !important;
    border-radius: 0 !important;
    background: #fff !important;
    outline: none !important;
    touch-action: none !important;
    user-select: none !important;
  }
  .pptx-ui-resize-handle::before {
    content: "";
    position: absolute;
    inset: calc(-1 * var(--pptx-ui-resize-hit-inset, ${Math.ceil((RESIZE_HIT_SLOP - 7) / 2)}px));
    pointer-events: auto;
  }
  .pptx-ui-resize-handle[data-anchor="n"],
  .pptx-ui-resize-handle[data-anchor="s"] { cursor: ns-resize !important; }
  .pptx-ui-resize-handle[data-anchor="e"],
  .pptx-ui-resize-handle[data-anchor="w"] { cursor: ew-resize !important; }
  .pptx-ui-resize-handle[data-anchor="ne"],
  .pptx-ui-resize-handle[data-anchor="sw"] { cursor: nesw-resize !important; }
  .pptx-ui-resize-handle[data-anchor="nw"],
  .pptx-ui-resize-handle[data-anchor="se"] { cursor: nwse-resize !important; }
  .pptx-ui-guide {
    position: absolute !important;
    z-index: 29 !important;
    background: ${STUDIO_INK} !important;
    pointer-events: none !important;
  }
  .pptx-ui-guide[data-axis="x"] { top: 0 !important; bottom: 0 !important; width: 1px !important; }
  .pptx-ui-guide[data-axis="y"] { left: 0 !important; right: 0 !important; height: 1px !important; }
  @media (prefers-reduced-motion: reduce) {
    [data-pptx-ui-studio-dragging="true"],
    [data-pptx-ui-studio-lift="true"],
    [data-pptx-ui-studio-reorder="true"],
    .pptx-ui-gap-handle {
      transition: none !important;
    }
  }
`;

function slideScale(slide: HTMLElement): { readonly x: number; readonly y: number; readonly bounds: DOMRect } {
  const bounds = slide.getBoundingClientRect();
  return {
    x: bounds.width > 0 ? slide.offsetWidth / bounds.width : 1,
    y: bounds.height > 0 ? slide.offsetHeight / bounds.height : 1,
    bounds,
  };
}

function elementOverlayRect(element: HTMLElement, slide: HTMLElement): OverlayRect {
  const scale = slideScale(slide);
  const bounds = element.getBoundingClientRect();
  return {
    id: element.dataset.nodeId ?? "",
    left: (bounds.left - scale.bounds.left) * scale.x,
    top: (bounds.top - scale.bounds.top) * scale.y,
    width: bounds.width * scale.x,
    height: bounds.height * scale.y,
  };
}

export function collectOverlayRects(elements: readonly HTMLElement[], slide: HTMLElement): OverlayRect[] {
  return elements.map((element) => elementOverlayRect(element, slide)).filter((rect) => rect.id.length > 0);
}

export function installStudioPreviewOverlay(options: StudioPreviewOverlayOptions): StudioPreviewOverlay {
  const {
    iframe,
    iframeDocument,
    onSelectNode,
    onReorderNode,
    onSectionGapChange,
    onSetStyle,
    onSetText,
    readStyle,
    persistMeasure,
    persistFreeform,
    readParentId,
  } = options;
  const semanticCanvas = options.semanticCanvas !== false;
  iframeDocument.documentElement.dataset.pptxUiSemanticCanvas = semanticCanvas ? "true" : "false";
  let slideId = options.slideId;
  let sectionGap = options.sectionGap;
  const cleanups: Array<() => void> = [];
  const measureCleanups: Array<() => void> = [];
  let selectedNodeId = options.selectedNodeId;
  let finishActiveEdit: ((action: InlineTextEditAction) => void) | undefined;
  let sessionLocked = false;
  let suppressClick = false;
  let cancelActivePointer: (() => void) | undefined;

  const style = iframeDocument.createElement("style");
  style.dataset.pptxUiStudioSelection = "true";
  style.textContent = STUDIO_PREVIEW_OVERLAY_CSS;
  iframeDocument.head?.append(style);

  const slideCards = Array.from(iframeDocument.querySelectorAll<HTMLElement>(".slide-card"));
  for (const card of slideCards) card.hidden = true;
  const activeSlide = iframeDocument.getElementById(`preview-${slideId}`) as HTMLElement | null;
  const visibleSlide = activeSlide ?? slideCards[0];
  visibleSlide?.removeAttribute("hidden");
  const compiledSlide = visibleSlide?.querySelector<HTMLElement>(".slide");
  const fitCompiledSlide = () => {
    if (!compiledSlide) return;
    const sourceWidth = Number.parseFloat(compiledSlide.style.width);
    const sourceHeight = Number.parseFloat(compiledSlide.style.height);
    if (!(sourceWidth > 0) || !(sourceHeight > 0)) return;
    const scale = Math.min(iframe.clientWidth / sourceWidth, iframe.clientHeight / sourceHeight);
    iframeDocument.documentElement.style.setProperty("--pptx-ui-studio-scale", String(scale));
  };
  fitCompiledSlide();
  if (typeof ResizeObserver !== "undefined") {
    const frameObserver = new ResizeObserver(fitCompiledSlide);
    frameObserver.observe(iframe);
    cleanups.push(() => frameObserver.disconnect());
  }

  const semanticElements = () => Array.from(iframeDocument.querySelectorAll<HTMLElement>("[data-node-id]"));
  const metricElements = () =>
    semanticElements().filter((element) => {
      const id = element.dataset.nodeId;
      return Boolean(id && isMetricCardNodeId(id));
    });

  const clearStudioMarks = (names: readonly string[]) => {
    for (const name of names) {
      for (const element of Array.from(iframeDocument.querySelectorAll(`[${name}]`))) {
        element.removeAttribute(name);
      }
    }
  };

  const applySelectionMarkers = () => {
    clearStudioMarks(["data-pptx-ui-studio-selected", "data-pptx-ui-studio-context"]);
    if (!selectedNodeId) return;
    const contextId = metricContextId(selectedNodeId);
    for (const element of semanticElements()) {
      const id = element.getAttribute("data-node-id");
      if (id === selectedNodeId) element.setAttribute("data-pptx-ui-studio-selected", "true");
      if (contextId && id === contextId) element.setAttribute("data-pptx-ui-studio-context", "true");
    }
  };

  const markReorderCards = () => {
    if (!semanticCanvas) {
      for (const card of metricElements()) card.removeAttribute("data-pptx-ui-studio-reorder");
      return;
    }
    for (const card of metricElements()) {
      if (readStyle?.(card.dataset.nodeId ?? "")?.position === "absolute") {
        card.removeAttribute("data-pptx-ui-studio-reorder");
        continue;
      }
      card.setAttribute("data-pptx-ui-studio-reorder", "true");
    }
  };

  const canPersistFreeform = (nodeId: string): boolean => {
    if (persistFreeform) return persistFreeform(nodeId);
    return freeformWriteSurvivesTargetCompose({ nodeId });
  };

  const hitSemanticAtClient = (clientX: number, clientY: number): HTMLElement | undefined => {
    const hits = semanticElements()
      .map((element) => ({ element, bounds: element.getBoundingClientRect() }))
      .filter(
        ({ bounds }) =>
          bounds.width > 0 &&
          bounds.height > 0 &&
          clientX >= bounds.left &&
          clientX <= bounds.right &&
          clientY >= bounds.top &&
          clientY <= bounds.bottom,
      )
      .sort((left, right) => left.bounds.width * left.bounds.height - right.bounds.width * right.bounds.height);
    return hits[0]?.element;
  };

  const presentNodeIds = (): string[] =>
    semanticElements().flatMap((element) => (element.dataset.nodeId ? [element.dataset.nodeId] : []));

  const resolveMoveHostId = (hitId: string | undefined): string | undefined => {
    return resolvePlaceableHostId(hitId, presentNodeIds(), slideId);
  };

  const autoLayoutMetricIds = (): string[] =>
    metricElements().flatMap((item) => {
      const id = item.dataset.nodeId;
      if (!id || readStyle?.(id)?.position === "absolute") return [];
      return [id];
    });

  const autoLayoutMetricElements = (): HTMLElement[] => {
    const ids = new Set(autoLayoutMetricIds());
    return metricElements().filter((item) => ids.has(item.dataset.nodeId ?? ""));
  };

  const commitParent = (
    nodeId: string,
    nodes?: readonly OverlayRect[],
  ): Pick<FreeformBox, "left" | "top"> | undefined => {
    const rects = nodes ?? (compiledSlide ? collectOverlayRects(semanticElements(), compiledSlide) : []);
    return documentParentOrigin(nodeId, slideId, readParentId, rects);
  };

  const snapThreshold = (): number =>
    compiledSlide ? snapThresholdInSlide(slideScale(compiledSlide).x) : FREEFORM_SNAP_THRESHOLD;

  const applyGroupTranslate = (
    elements: readonly HTMLElement[],
    dx: number,
    dy: number,
    origins: ReadonlyMap<HTMLElement, string>,
  ) => {
    for (const element of elements) {
      const previous = origins.get(element) ?? "";
      if (dx === 0 && dy === 0) {
        if (previous) element.style.setProperty("transform", previous);
        else element.style.removeProperty("transform");
        continue;
      }
      element.style.setProperty("transform", `${previous} translate(${dx}px, ${dy}px)`.trim(), "important");
    }
  };

  const applyGroupResize = (
    elements: readonly HTMLElement[],
    origin: FreeformBox,
    next: FreeformBox,
    startRects: ReadonlyMap<HTMLElement, OverlayRect>,
    origins: ReadonlyMap<HTMLElement, string>,
  ) => {
    const sx = origin.width > 0 ? next.width / origin.width : 1;
    const sy = origin.height > 0 ? next.height / origin.height : 1;
    for (const element of elements) {
      const rect = startRects.get(element);
      const previous = origins.get(element) ?? "";
      if (!rect) continue;
      const dx = next.left + (rect.left - origin.left) * sx - rect.left;
      const dy = next.top + (rect.top - origin.top) * sy - rect.top;
      element.style.setProperty("transform-origin", "0 0", "important");
      element.style.setProperty(
        "transform",
        `${previous} translate(${dx}px, ${dy}px) scale(${sx}, ${sy})`.trim(),
        "important",
      );
    }
  };

  const restoreGroupTransforms = (elements: readonly HTMLElement[], origins: ReadonlyMap<HTMLElement, string>) => {
    for (const element of elements) {
      const previous = origins.get(element) ?? "";
      if (previous) element.style.setProperty("transform", previous);
      else element.style.removeProperty("transform");
      element.style.removeProperty("transform-origin");
      element.removeAttribute("data-pptx-ui-studio-lift");
      element.removeAttribute("data-pptx-ui-studio-dragging");
    }
  };

  let guideNodes: HTMLElement[] = [];
  const clearGuides = () => {
    for (const guide of guideNodes) guide.remove();
    guideNodes = [];
  };
  const showGuides = (guides: readonly SnapGuide[]) => {
    clearGuides();
    if (!compiledSlide) return;
    for (const guide of guides) {
      const line = iframeDocument.createElement("div");
      line.className = "pptx-ui-guide";
      line.dataset.axis = guide.axis;
      if (guide.axis === "x") line.style.left = `${guide.position}px`;
      else line.style.top = `${guide.position}px`;
      compiledSlide.append(line);
      guideNodes.push(line);
    }
  };

  const commitFreeformBox = (hostId: string, box: FreeformBox, parent?: Pick<FreeformBox, "left" | "top">) => {
    onSetStyle(hostId, stylePatchForFreeform(parentRelativeBox(box, parent)));
  };

  const click = (event: MouseEvent) => {
    if (suppressClick) {
      event.preventDefault();
      event.stopPropagation();
      suppressClick = false;
      return;
    }
    const target = event.target as { closest?: (selector: string) => Element | null } | null;
    if (target?.closest?.("[data-pptx-ui-studio-editing='true']")) return;
    finishActiveEdit?.("commit");
    const pointHits = (
      typeof iframeDocument.elementsFromPoint === "function"
        ? iframeDocument.elementsFromPoint(event.clientX, event.clientY)
        : []
    ).flatMap((element) => {
      const candidate = element.matches("[data-node-id]") ? element : element.closest("[data-node-id]");
      return candidate ? [candidate as HTMLElement] : [];
    });
    const geometricHits = Array.from(new Set([...pointHits, ...semanticElements()]))
      .map((element) => ({ element, bounds: element.getBoundingClientRect() }))
      .filter(
        ({ bounds }) =>
          bounds.width > 0 &&
          bounds.height > 0 &&
          event.clientX >= bounds.left &&
          event.clientX <= bounds.right &&
          event.clientY >= bounds.top &&
          event.clientY <= bounds.bottom,
      )
      .sort((left, right) => left.bounds.width * left.bounds.height - right.bounds.width * right.bounds.height);
    const selected = geometricHits[0]?.element ?? target?.closest?.("[data-node-id]");
    const nodeId = selected?.getAttribute("data-node-id");
    if (!nodeId) return;
    event.preventDefault();
    selectedNodeId = nodeId;
    applySelectionMarkers();
    onSelectNode(nodeId);
  };
  iframeDocument.addEventListener("click", click);
  cleanups.push(() => iframeDocument.removeEventListener("click", click));

  const beginInlineTextEdit = (textNode: HTMLElement, nodeId: string) => {
    finishActiveEdit?.("commit");
    const host = textNode.querySelector<HTMLElement>("span") ?? textNode;
    const original = host.textContent ?? "";
    let done = false;
    host.setAttribute("contenteditable", "plaintext-only");
    if (host.contentEditable !== "plaintext-only" && host.contentEditable !== "true") {
      host.contentEditable = "true";
    }
    host.spellcheck = false;
    textNode.setAttribute("data-pptx-ui-studio-editing", "true");
    host.setAttribute("data-pptx-ui-studio-editing", "true");
    selectedNodeId = nodeId;
    applySelectionMarkers();
    onSelectNode(nodeId);
    host.focus();
    const selection = iframeDocument.getSelection?.();
    if (selection) {
      const range = iframeDocument.createRange();
      range.selectNodeContents(host);
      selection.removeAllRanges();
      selection.addRange(range);
    }
    const finish = (action: InlineTextEditAction) => {
      if (done) return;
      done = true;
      if (finishActiveEdit === finish) finishActiveEdit = undefined;
      host.removeEventListener("keydown", onKeyDown);
      host.removeEventListener("blur", onBlur);
      host.removeAttribute("contenteditable");
      host.contentEditable = "inherit";
      textNode.removeAttribute("data-pptx-ui-studio-editing");
      host.removeAttribute("data-pptx-ui-studio-editing");
      const decision = decideInlineTextEdit(original, host.textContent ?? "", action);
      selectedNodeId = nodeId;
      applySelectionMarkers();
      if (decision.kind === "commit") onSetText(nodeId, decision.text);
      else if (action === "cancel") host.textContent = original;
      if (iframeDocument.activeElement === host) host.blur();
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Enter" && !event.shiftKey) {
        event.preventDefault();
        finish("commit");
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        finish("cancel");
      }
    };
    const onBlur = () => finish("commit");
    host.addEventListener("keydown", onKeyDown);
    host.addEventListener("blur", onBlur);
    finishActiveEdit = finish;
  };
  cleanups.push(() => finishActiveEdit?.("cancel"));

  const dblclick = (event: MouseEvent) => {
    if (!semanticCanvas) return;
    const target = event.target as { closest?: (selector: string) => Element | null } | null;
    const textNode = target?.closest?.('[data-node-type="text"]') as HTMLElement | null;
    const nodeId = textNode?.getAttribute("data-node-id");
    if (!textNode || !nodeId) return;
    event.preventDefault();
    event.stopPropagation();
    beginInlineTextEdit(textNode, nodeId);
  };
  iframeDocument.addEventListener("dblclick", dblclick);
  cleanups.push(() => iframeDocument.removeEventListener("dblclick", dblclick));

  const clearDropFeedback = () => {
    for (const element of metricElements()) {
      element.removeAttribute("data-pptx-ui-studio-drop-target");
      element.querySelector(".pptx-ui-drop-indicator")?.remove();
    }
  };

  const showDropFeedback = (target: HTMLElement, axis: MeasureAxis, sourceIndex: number, targetIndex: number) => {
    clearDropFeedback();
    target.setAttribute("data-pptx-ui-studio-drop-target", "true");
    const previousPosition = target.style.position;
    if (getComputedStyle(target).position === "static") target.style.setProperty("position", "relative", "important");
    const indicator = iframeDocument.createElement("span");
    indicator.className = "pptx-ui-drop-indicator";
    indicator.dataset.axis = axis;
    indicator.dataset.edge = sourceIndex < targetIndex ? "end" : "start";
    indicator.dataset.previousPosition = previousPosition;
    target.append(indicator);
  };

  const restoreCardTransforms = (cards: readonly HTMLElement[], origins: ReadonlyMap<HTMLElement, string>) => {
    for (const [element, previous] of origins) {
      if (previous) element.style.setProperty("transform", previous);
      else element.style.removeProperty("transform");
    }
    for (const card of cards) card.removeAttribute("data-pptx-ui-studio-dragging");
    for (const element of origins.keys()) element.removeAttribute("data-pptx-ui-studio-lift");
    clearDropFeedback();
  };

  const beginCardLift = (card: HTMLElement, originX: number, originY: number) => {
    const cards = autoLayoutMetricElements();
    if (!cards.includes(card) || !compiledSlide) return undefined;
    const sourceId = card.dataset.nodeId;
    if (!sourceId) return undefined;
    sessionLocked = true;
    selectedNodeId = sourceId;
    applySelectionMarkers();
    onSelectNode(sourceId);
    const scale = slideScale(compiledSlide);
    const axis = inferLayoutAxis(cards.map((item) => elementOverlayRect(item, compiledSlide))) ?? "x";
    const centers = cards.map((item) => centerAlong(elementOverlayRect(item, compiledSlide), axis));
    const sizes = cards.map((item) =>
      axis === "x" ? elementOverlayRect(item, compiledSlide).width : elementOverlayRect(item, compiledSlide).height,
    );
    const sourceIndex = cards.indexOf(card);
    const parent = smallestContainingParent(
      elementOverlayRect(card, compiledSlide),
      collectOverlayRects(semanticElements(), compiledSlide),
    );
    const parentStyle = parent ? readStyle?.(parent.id) : undefined;
    const gap = (axis === "x" ? parentStyle?.columnGap : parentStyle?.rowGap) ?? parentStyle?.gap ?? sectionGap;
    const startPointer = clientToSlide(
      axis === "x" ? originX : originY,
      axis === "x" ? scale.bounds.left : scale.bounds.top,
      axis === "x" ? scale.x : scale.y,
    );
    const members = new Map(
      cards.map((item) => [item, nodesInMetricCard(item.dataset.nodeId ?? "", semanticElements())] as const),
    );
    const origins = new Map<HTMLElement, string>();
    for (const group of members.values()) {
      for (const element of group) origins.set(element, element.style.transform);
    }
    card.setAttribute("data-pptx-ui-studio-dragging", "true");
    for (const element of members.get(card) ?? [card]) element.setAttribute("data-pptx-ui-studio-lift", "true");
    let dropIndex = reorderDropTargetIndex(sourceIndex, centers, startPointer);

    const pointerAlong = (event: PointerEvent) => {
      const client = pointerClientInIframe(event, iframe);
      return clientToSlide(
        axis === "x" ? client.x : client.y,
        axis === "x" ? scale.bounds.left : scale.bounds.top,
        axis === "x" ? scale.x : scale.y,
      );
    };

    const move = (event: PointerEvent) => {
      const preview = reorderPreviewDelta(sourceIndex, pointerAlong(event), startPointer, centers, sizes, gap);
      dropIndex = preview.dropIndex;
      for (const [index, item] of cards.entries()) {
        const shift = index === sourceIndex ? preview.sourceDelta : (preview.shifts[index] ?? 0);
        const live = axis === "x" ? `translate(${shift}px, 0px)` : `translate(0px, ${shift}px)`;
        for (const element of members.get(item) ?? [item]) {
          const previous = origins.get(element) ?? "";
          element.style.setProperty("transform", `${previous} ${live}`.trim(), "important");
        }
      }
      const target = dropIndex === undefined ? undefined : cards[dropIndex];
      if (target && target !== card) showDropFeedback(target, axis, sourceIndex, dropIndex ?? sourceIndex);
      else clearDropFeedback();
    };

    const finish = (commit: boolean) => {
      sessionLocked = false;
      const target = dropIndex === undefined ? undefined : cards[dropIndex];
      const targetId = target?.dataset.nodeId;
      restoreCardTransforms(cards, origins);
      const reordered = Boolean(commit && targetId && targetId !== sourceId);
      if (reordered && targetId) {
        suppressClick = true;
        onReorderNode(sourceId, targetId);
      }
      rebuildSelectionMeasures();
      return reordered;
    };

    return { move, finish };
  };

  const beginFreeformMove = (host: HTMLElement, hostId: string, originX: number, originY: number) => {
    if (!compiledSlide || !canPersistFreeform(hostId)) return undefined;
    sessionLocked = true;
    selectedNodeId = hostId;
    applySelectionMarkers();
    onSelectNode(hostId);
    const scale = slideScale(compiledSlide);
    const originSlide = slidePointFromClient(originX, originY, scale);
    const members = nodesInSemanticGroup(hostId, semanticElements());
    const origins = new Map(members.map((element) => [element, element.style.transform] as const));
    const startRects = new Map(
      members.map((element) => [element, elementOverlayRect(element, compiledSlide)] as const),
    );
    const hostRect = startRects.get(host) ?? elementOverlayRect(host, compiledSlide);
    const nodes = collectOverlayRects(semanticElements(), compiledSlide);
    const parent = commitParent(hostId, nodes);
    const siblings = nodes.filter(
      (node) => node.id !== hostId && !node.id.startsWith(`${hostId}--`) && node.width > 0 && node.height > 0,
    );
    host.setAttribute("data-pptx-ui-studio-dragging", "true");
    for (const element of members) element.setAttribute("data-pptx-ui-studio-lift", "true");
    let live: FreeformBox = hostRect;

    const move = (event: PointerEvent) => {
      const client = pointerClientInIframe(event, iframe);
      const point = slidePointFromClient(client.x, client.y, scale);
      const raw: FreeformBox = {
        left: hostRect.left + (point.x - originSlide.x),
        top: hostRect.top + (point.y - originSlide.y),
        width: hostRect.width,
        height: hostRect.height,
      };
      const snapped = snapFreeformBox(
        raw,
        siblings,
        { width: compiledSlide.offsetWidth, height: compiledSlide.offsetHeight },
        snapThreshold(),
      );
      live = snapped.box;
      applyGroupTranslate(members, live.left - hostRect.left, live.top - hostRect.top, origins);
      showGuides(snapped.guides);
    };

    const finish = (commit: boolean) => {
      sessionLocked = false;
      const moved = live.left !== hostRect.left || live.top !== hostRect.top;
      restoreGroupTransforms(members, origins);
      clearGuides();
      if (commit && moved) {
        suppressClick = true;
        commitFreeformBox(hostId, live, parent);
      }
      rebuildSelectionMeasures();
    };

    return { move, finish };
  };

  const pointerDown = (event: PointerEvent) => {
    if (!semanticCanvas) return;
    if (event.button !== 0) return;
    if (iframeDocument.querySelector("[data-pptx-ui-studio-editing='true']")) return;
    const target = event.target as { closest?: (selector: string) => Element | null } | null;
    if (target?.closest?.(".pptx-ui-gap-handle, .pptx-ui-resize-handle")) return;
    const startClient = pointerClientInIframe(event, iframe);
    const startX = Number.isFinite(startClient.x) ? startClient.x : 0;
    const startY = Number.isFinite(startClient.y) ? startClient.y : 0;
    const hit = hitSemanticAtClient(startX, startY) ?? (target?.closest?.("[data-node-id]") as HTMLElement | null);
    const cards = metricElements();
    const cardIds = cards.flatMap((item) => (item.dataset.nodeId ? [item.dataset.nodeId] : []));
    const fromId = metricCardIdFromHit(hit?.dataset.nodeId, cardIds);
    const fromPoint = metricCardIdAtClientPoint(
      startX,
      startY,
      cards
        .map((item) => {
          const bounds = item.getBoundingClientRect();
          return {
            id: item.dataset.nodeId ?? "",
            left: bounds.left,
            top: bounds.top,
            right: bounds.right,
            bottom: bounds.bottom,
          };
        })
        .filter((item) => item.id.length > 0),
    );
    const layoutCardIds = autoLayoutMetricIds();
    const reorderId = fromId ?? fromPoint;
    const card =
      reorderId && layoutCardIds.includes(reorderId)
        ? cards.find((item) => item.dataset.nodeId === reorderId)
        : undefined;
    const hostId = card?.dataset.nodeId ?? resolveMoveHostId(hit?.dataset.nodeId);
    const host = card ?? (hostId ? semanticElements().find((element) => element.dataset.nodeId === hostId) : undefined);
    const canReorder = Boolean(card && layoutCardIds.length >= 2);
    const placed = Boolean(hostId && readStyle?.(hostId)?.position === "absolute" && canPersistFreeform(hostId));
    if (!host || !hostId || hostId === slideId || (!canReorder && !placed)) return;
    cancelActivePointer?.();
    const pointerId = event.pointerId;
    const captureHost = hit ?? host;
    captureHost.setPointerCapture?.(pointerId);
    let gesture: { move: (event: PointerEvent) => void; finish: (commit: boolean) => boolean | void } | undefined;
    let freeform: { move: (event: PointerEvent) => void; finish: (commit: boolean) => boolean | void } | undefined;
    let finished = false;

    const onMove = (moveEvent: PointerEvent) => {
      const client = pointerClientInIframe(moveEvent, iframe);
      const dx = (Number.isFinite(client.x) ? client.x : startX) - startX;
      const dy = (Number.isFinite(client.y) ? client.y : startY) - startY;
      if (!gesture && !freeform && passedReorderThreshold(dx, dy)) {
        suppressClick = true;
        if (canReorder && card) {
          gesture = beginCardLift(card, startX, startY);
        } else if (placed) {
          freeform = beginFreeformMove(host, hostId, startX, startY);
        }
      }
      (freeform ?? gesture)?.move(moveEvent);
    };
    const stop = (commit: boolean) => {
      if (finished) return;
      finished = true;
      if (cancelActivePointer === cancel) cancelActivePointer = undefined;
      iframeDocument.removeEventListener("pointermove", onMove);
      iframeDocument.removeEventListener("pointerup", onUp);
      iframeDocument.removeEventListener("pointercancel", onCancel);
      if (typeof window !== "undefined") {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        window.removeEventListener("pointercancel", onCancel);
      }
      if (captureHost.hasPointerCapture?.(pointerId)) captureHost.releasePointerCapture?.(pointerId);
      if (freeform) freeform.finish(commit);
      else if (gesture) gesture.finish(commit);
      clearGuides();
    };
    const cancel = () => stop(false);
    const onUp = () => stop(true);
    const onCancel = () => stop(false);
    cancelActivePointer = cancel;
    iframeDocument.addEventListener("pointermove", onMove);
    iframeDocument.addEventListener("pointerup", onUp);
    iframeDocument.addEventListener("pointercancel", onCancel);
    if (typeof window !== "undefined") {
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
      window.addEventListener("pointercancel", onCancel);
    }
  };
  iframeDocument.addEventListener("pointerdown", pointerDown);
  cleanups.push(() => {
    iframeDocument.removeEventListener("pointerdown", pointerDown);
    cancelActivePointer?.();
  });

  const bindMeasureHandle = (
    handle: HTMLElement,
    spec: MeasureSpec,
    preview: (next: number) => void,
    restore: () => void,
    commit: (next: number) => void,
    snap: (value: number) => number = snapEvenSpacing,
  ) => {
    const label = handle.querySelector<HTMLElement>(".pptx-ui-gap-label");
    const interaction = { hover: false, focus: false, dragging: false };
    const syncChrome = () => setGapOverlayChrome(handle, interaction);
    const showValue = (value: number) => {
      handle.dataset.gapLabel = `${value}`;
      handle.setAttribute("aria-valuenow", `${value}`);
      handle.setAttribute("aria-valuetext", `${value} points`);
      if (label) label.textContent = `${value}`;
    };
    const pointerStart = (event: PointerEvent) => {
      event.preventDefault();
      event.stopPropagation();
      const start = spec.axis === "x" ? event.clientX : event.clientY;
      const scale = compiledSlide ? (spec.axis === "x" ? slideScale(compiledSlide).x : slideScale(compiledSlide).y) : 1;
      let next = spec.value;
      sessionLocked = true;
      interaction.dragging = true;
      syncChrome();
      handle.setPointerCapture?.(event.pointerId);
      const pointerMove = (moveEvent: PointerEvent) => {
        const pointer = spec.axis === "x" ? moveEvent.clientX : moveEvent.clientY;
        const inward = spec.edge === "left" || spec.edge === "top" ? -1 : 1;
        next = snap(spec.value + (pointer - start) * scale * inward);
        showValue(next);
        preview(next);
      };
      const finishPointer = (shouldCommit: boolean) => {
        handle.removeEventListener("pointermove", pointerMove);
        handle.removeEventListener("pointerup", pointerUp);
        handle.removeEventListener("pointercancel", pointerCancel);
        interaction.dragging = false;
        sessionLocked = false;
        syncChrome();
        if (shouldCommit && next !== spec.value) commit(next);
        else {
          restore();
          showValue(spec.value);
        }
      };
      const pointerUp = () => finishPointer(true);
      const pointerCancel = () => finishPointer(false);
      handle.addEventListener("pointermove", pointerMove);
      handle.addEventListener("pointerup", pointerUp);
      handle.addEventListener("pointercancel", pointerCancel);
    };
    const keyDown = (event: KeyboardEvent) => {
      const along =
        spec.axis === "y"
          ? event.key === "ArrowUp"
            ? -SECTION_GAP_STEP
            : event.key === "ArrowDown"
              ? SECTION_GAP_STEP
              : 0
          : event.key === "ArrowLeft"
            ? -SECTION_GAP_STEP
            : event.key === "ArrowRight"
              ? SECTION_GAP_STEP
              : 0;
      const signed = spec.edge === "left" || spec.edge === "top" ? -along : along;
      if (signed === 0) return;
      event.preventDefault();
      event.stopPropagation();
      commit(snap(spec.value + signed));
    };
    const stopClick = (event: MouseEvent) => {
      event.preventDefault();
      event.stopPropagation();
    };
    const onMouseEnter = () => {
      interaction.hover = true;
      syncChrome();
    };
    const onMouseLeave = () => {
      interaction.hover = false;
      syncChrome();
    };
    const onFocus = () => {
      interaction.focus = true;
      syncChrome();
    };
    const onBlur = () => {
      interaction.focus = false;
      syncChrome();
    };
    handle.addEventListener("pointerdown", pointerStart);
    handle.addEventListener("keydown", keyDown);
    handle.addEventListener("click", stopClick);
    handle.addEventListener("mouseenter", onMouseEnter);
    handle.addEventListener("mouseleave", onMouseLeave);
    handle.addEventListener("focus", onFocus);
    handle.addEventListener("blur", onBlur);
    syncChrome();
    return () => {
      handle.removeEventListener("pointerdown", pointerStart);
      handle.removeEventListener("keydown", keyDown);
      handle.removeEventListener("click", stopClick);
      handle.removeEventListener("mouseenter", onMouseEnter);
      handle.removeEventListener("mouseleave", onMouseLeave);
      handle.removeEventListener("focus", onFocus);
      handle.removeEventListener("blur", onBlur);
      handle.remove();
    };
  };

  const createMeasureHandle = (
    spec: MeasureSpec,
    extra?: { readonly section?: boolean; readonly label?: string },
  ): HTMLElement => {
    const handle = iframeDocument.createElement("div");
    handle.className = "pptx-ui-gap-handle";
    handle.tabIndex = 0;
    handle.setAttribute("role", "separator");
    handle.setAttribute("aria-orientation", spec.axis === "x" ? "vertical" : "horizontal");
    handle.setAttribute(
      "aria-label",
      extra?.label ??
        (spec.kind === "gap" ? "Drag to change spacing" : `Drag to change ${spec.edge ?? "padding"} padding`),
    );
    if (extra?.section) {
      handle.setAttribute("aria-valuemin", `${SECTION_GAP_MIN}`);
      handle.setAttribute("aria-valuemax", `${SECTION_GAP_MAX}`);
    }
    handle.setAttribute("aria-valuenow", `${spec.value}`);
    handle.setAttribute("aria-valuetext", `${spec.value} points`);
    handle.dataset.axis = spec.axis;
    handle.dataset.measure = spec.kind;
    handle.dataset.targetId = spec.targetId;
    handle.dataset.gapLabel = `${spec.value}`;
    if (spec.edge) handle.dataset.edge = spec.edge;
    if (extra?.section) handle.dataset.sectionGap = "true";
    const band = iframeDocument.createElement("span");
    band.className = "pptx-ui-gap-band";
    band.setAttribute("aria-hidden", "true");
    band.hidden = true;
    const label = iframeDocument.createElement("span");
    label.className = "pptx-ui-gap-label";
    label.setAttribute("aria-hidden", "true");
    label.hidden = true;
    label.textContent = `${spec.value}`;
    handle.append(band, label);
    return handle;
  };

  const placeHandleFromRects = (
    handle: HTMLElement,
    spec: MeasureSpec,
    before?: OverlayRect,
    after?: OverlayRect,
    parent?: OverlayRect,
  ) => {
    if (spec.kind === "gap" && before && after) {
      if (spec.axis === "y") {
        const extent = Math.max(4, startAlong(after, "y") - endAlong(before, "y"));
        handle.style.left = `${Math.min(before.left, after.left)}px`;
        handle.style.width = `${Math.max(44, Math.min(before.width, after.width))}px`;
        handle.style.top = `${(endAlong(before, "y") + startAlong(after, "y")) / 2}px`;
        handle.style.setProperty("--pptx-ui-gap-hit-height", `${extent}px`);
        return;
      }
      const extent = Math.max(4, startAlong(after, "x") - endAlong(before, "x"));
      handle.style.top = `${Math.min(before.top, after.top)}px`;
      handle.style.height = `${Math.max(44, Math.min(before.height, after.height))}px`;
      handle.style.left = `${(endAlong(before, "x") + startAlong(after, "x")) / 2}px`;
      handle.style.setProperty("--pptx-ui-gap-hit-height", `${extent}px`);
      return;
    }
    if (!parent || !spec.edge) return;
    const size = Math.max(4, spec.value);
    if (spec.edge === "top" || spec.edge === "bottom") {
      handle.style.left = `${parent.left}px`;
      handle.style.width = `${Math.max(44, parent.width)}px`;
      handle.style.top = `${spec.edge === "top" ? parent.top + spec.value / 2 : overlayRectBottom(parent) - spec.value / 2}px`;
      handle.style.setProperty("--pptx-ui-gap-hit-height", `${size}px`);
      return;
    }
    handle.style.top = `${parent.top}px`;
    handle.style.height = `${Math.max(44, parent.height)}px`;
    handle.style.left = `${spec.edge === "left" ? parent.left + spec.value / 2 : overlayRectRight(parent) - spec.value / 2}px`;
    handle.style.setProperty("--pptx-ui-gap-hit-height", `${size}px`);
  };

  const translateElements = (
    elements: readonly HTMLElement[],
    axis: MeasureAxis,
    delta: number,
    origins: ReadonlyMap<HTMLElement, string>,
  ) => {
    for (const element of elements) {
      const previous = origins.get(element) ?? "";
      if (delta === 0) {
        if (previous) element.style.setProperty("transform", previous);
        else element.style.removeProperty("transform");
        continue;
      }
      const live = axis === "x" ? `translate(${delta}px, 0px)` : `translate(0px, ${delta}px)`;
      element.style.setProperty("transform", `${previous} ${live}`.trim(), "important");
    }
  };

  const rebuildSelectionMeasures = () => {
    for (const cleanup of measureCleanups.splice(0)) cleanup();
    if (!semanticCanvas || !compiledSlide || !selectedNodeId) return;
    const nodes = collectOverlayRects(semanticElements(), compiledSlide);
    const measures = measuresForSelection(selectedNodeId, nodes, slideId, readStyle, persistMeasure);
    for (const spec of measures) {
      const handle = createMeasureHandle(spec);
      const parent = nodes.find((node) => node.id === spec.targetId);
      const before = spec.beforeId ? nodes.find((node) => node.id === spec.beforeId) : undefined;
      const after = spec.afterId ? nodes.find((node) => node.id === spec.afterId) : undefined;
      compiledSlide.append(handle);
      placeHandleFromRects(handle, spec, before, after, parent);
      const affected =
        spec.kind === "gap"
          ? semanticElements().filter((element) => {
              const id = element.dataset.nodeId;
              if (!id || !after) return false;
              return (
                id === after.id ||
                nodes.some(
                  (node) =>
                    node.id === id &&
                    after &&
                    startAlong(node, spec.axis) >= startAlong(after, spec.axis) &&
                    rectContains(parent ?? after, node, 8),
                )
              );
            })
          : spec.edge
            ? semanticElements().filter((element) => {
                const id = element.dataset.nodeId;
                return Boolean(
                  id &&
                  parent &&
                  rectContains(parent, nodes.find((node) => node.id === id) ?? parent) &&
                  id !== parent.id,
                );
              })
            : [];
      const origins = new Map(affected.map((element) => [element, element.style.transform] as const));
      const preview = (next: number) => {
        const delta = next - spec.value;
        handle.style.setProperty("--pptx-ui-gap-center-drag", `${delta / 2}px`);
        handle.style.setProperty("--pptx-ui-gap-hit-height", `${Math.max(4, spec.value + delta)}px`);
        if (spec.kind === "padding" && (spec.edge === "right" || spec.edge === "bottom")) return;
        translateElements(affected, spec.axis, delta, origins);
      };
      const restore = () => {
        handle.style.removeProperty("--pptx-ui-gap-center-drag");
        handle.style.setProperty("--pptx-ui-gap-hit-height", `${Math.max(4, spec.value)}px`);
        translateElements(affected, spec.axis, 0, origins);
      };
      const commit = (next: number) => {
        if (spec.targetId === slideId && spec.kind === "gap") onSectionGapChange(next);
        else
          onSetStyle(
            spec.targetId,
            stylePatchForMeasure(spec.kind, next, spec.edge, readStyle?.(spec.targetId)?.padding),
          );
      };
      measureCleanups.push(bindMeasureHandle(handle, spec, preview, restore, commit), restore);
    }
    bindResizeHandles();
  };

  const placeResizeHandle = (handle: HTMLElement, box: FreeformBox, anchor: ResizeHandleAnchor) => {
    const x = anchor.includes("w") ? box.left : anchor.includes("e") ? overlayRectRight(box) : box.left + box.width / 2;
    const y = anchor.includes("n") ? box.top : anchor.includes("s") ? overlayRectBottom(box) : box.top + box.height / 2;
    handle.style.left = `${x}px`;
    handle.style.top = `${y}px`;
    handle.style.transform = "translate(-50%, -50%)";
  };

  const bindResizeHandles = () => {
    if (!semanticCanvas || !compiledSlide || !selectedNodeId) return;
    if (readStyle?.(selectedNodeId)?.position !== "absolute" || !canPersistFreeform(selectedNodeId)) return;
    const chromeId = selectedNodeId;
    if (chromeId === slideId || isComposedAutoLayoutId(chromeId)) return;
    const host = semanticElements().find((element) => element.dataset.nodeId === chromeId);
    if (!host) return;
    const origin = elementOverlayRect(host, compiledSlide);
    if (origin.width <= 0 || origin.height <= 0) return;
    const members = nodesInSemanticGroup(chromeId, semanticElements());
    const nodes = collectOverlayRects(semanticElements(), compiledSlide);
    const parent = commitParent(chromeId, nodes);
    const siblings = nodes.filter(
      (node) => node.id !== chromeId && !node.id.startsWith(`${chromeId}--`) && node.width > 0 && node.height > 0,
    );
    const handleInset = resizeHitInset(slideScale(compiledSlide).x);
    const valueNow = (box: FreeformBox, anchor: ResizeHandleAnchor) =>
      anchor.includes("e") || anchor.includes("w") ? Math.round(box.width) : Math.round(box.height);
    for (const anchor of resizeAnchorsForBox(origin)) {
      const handle = iframeDocument.createElement("div");
      handle.className = "pptx-ui-resize-handle";
      handle.tabIndex = 0;
      handle.dataset.anchor = anchor;
      handle.dataset.targetId = chromeId;
      handle.setAttribute("role", "slider");
      handle.setAttribute("aria-label", `Resize from the ${resizeAnchorLabel(anchor)}`);
      handle.setAttribute("aria-valuemin", `${FREEFORM_MIN_SIZE}`);
      handle.setAttribute("aria-valuenow", `${valueNow(origin, anchor)}`);
      handle.setAttribute("aria-valuetext", `${valueNow(origin, anchor)} points`);
      handle.style.setProperty("--pptx-ui-resize-hit-inset", `${handleInset}px`);
      placeResizeHandle(handle, origin, anchor);
      compiledSlide.append(handle);
      const pointerStart = (event: PointerEvent) => {
        if (event.button !== 0) return;
        event.preventDefault();
        event.stopPropagation();
        cancelActivePointer?.();
        sessionLocked = true;
        const scale = slideScale(compiledSlide);
        const startClient = pointerClientInIframe(event, iframe);
        const startSlide = slidePointFromClient(startClient.x, startClient.y, scale);
        const startRects = new Map(
          members.map((element) => [element, elementOverlayRect(element, compiledSlide)] as const),
        );
        const origins = new Map(members.map((element) => [element, element.style.transform] as const));
        for (const element of members) element.setAttribute("data-pptx-ui-studio-lift", "true");
        host.setAttribute("data-pptx-ui-studio-dragging", "true");
        let live: FreeformBox = origin;
        const pointerId = event.pointerId;
        handle.setPointerCapture?.(pointerId);
        const pointerMove = (moveEvent: PointerEvent) => {
          const client = pointerClientInIframe(moveEvent, iframe);
          const point = slidePointFromClient(client.x, client.y, scale);
          const resized = resizeBoxByAnchor(origin, anchor, point.x - startSlide.x, point.y - startSlide.y);
          const snapped = snapResizeBox(
            resized,
            anchor,
            siblings,
            { width: compiledSlide.offsetWidth, height: compiledSlide.offsetHeight },
            snapThreshold(),
          );
          live = snapped.box;
          handle.setAttribute("aria-valuenow", `${valueNow(live, anchor)}`);
          handle.setAttribute("aria-valuetext", `${valueNow(live, anchor)} points`);
          applyGroupResize(members, origin, live, startRects, origins);
          placeResizeHandle(handle, live, anchor);
          showGuides(snapped.guides);
        };
        const finishPointer = (shouldCommit: boolean) => {
          handle.removeEventListener("pointermove", pointerMove);
          handle.removeEventListener("pointerup", pointerUp);
          handle.removeEventListener("pointercancel", pointerCancel);
          if (typeof window !== "undefined") {
            window.removeEventListener("pointermove", pointerMove);
            window.removeEventListener("pointerup", pointerUp);
            window.removeEventListener("pointercancel", pointerCancel);
          }
          if (handle.hasPointerCapture?.(pointerId)) handle.releasePointerCapture?.(pointerId);
          if (cancelActivePointer === cancel) cancelActivePointer = undefined;
          sessionLocked = false;
          restoreGroupTransforms(members, origins);
          clearGuides();
          const changed =
            live.left !== origin.left ||
            live.top !== origin.top ||
            live.width !== origin.width ||
            live.height !== origin.height;
          if (shouldCommit && changed) {
            suppressClick = true;
            commitFreeformBox(chromeId, live, parent);
          }
          rebuildSelectionMeasures();
        };
        const pointerUp = () => finishPointer(true);
        const pointerCancel = () => finishPointer(false);
        const cancel = () => finishPointer(false);
        cancelActivePointer = cancel;
        handle.addEventListener("pointermove", pointerMove);
        handle.addEventListener("pointerup", pointerUp);
        handle.addEventListener("pointercancel", pointerCancel);
        if (typeof window !== "undefined") {
          window.addEventListener("pointermove", pointerMove);
          window.addEventListener("pointerup", pointerUp);
          window.addEventListener("pointercancel", pointerCancel);
        }
      };
      const stopClick = (event: MouseEvent) => {
        event.preventDefault();
        event.stopPropagation();
      };
      const keyResize = (event: KeyboardEvent) => {
        const delta = resizeNudgeDelta(anchor, event.key, event.shiftKey);
        if (!delta) return;
        event.preventDefault();
        event.stopPropagation();
        const next = snapResizeBox(
          resizeBoxByAnchor(origin, anchor, delta.dx, delta.dy),
          anchor,
          siblings,
          { width: compiledSlide.offsetWidth, height: compiledSlide.offsetHeight },
          0,
        ).box;
        commitFreeformBox(chromeId, next, parent);
      };
      handle.addEventListener("pointerdown", pointerStart);
      handle.addEventListener("click", stopClick);
      handle.addEventListener("keydown", keyResize);
      measureCleanups.push(() => {
        handle.removeEventListener("pointerdown", pointerStart);
        handle.removeEventListener("click", stopClick);
        handle.removeEventListener("keydown", keyResize);
        handle.remove();
      });
    }
  };

  if (semanticCanvas && compiledSlide) {
    const headerElement = semanticElements().find((element) => element.dataset.nodeId === `${slideId}--header`);
    const metricLayout = semanticElements().find((element) =>
      element.dataset.nodeId?.startsWith(`${slideId}--metrics--layout-`),
    );
    if (headerElement && metricLayout) {
      const spec: MeasureSpec = {
        key: `section:${slideId}`,
        kind: "gap",
        axis: "y",
        targetId: slideId,
        value: sectionGap,
        ...(headerElement.dataset.nodeId === undefined ? {} : { beforeId: headerElement.dataset.nodeId }),
        ...(metricLayout.dataset.nodeId === undefined ? {} : { afterId: metricLayout.dataset.nodeId }),
      };
      const gapHandle = createMeasureHandle(spec, {
        section: true,
        label: "Drag to change spacing between header and metrics",
      });
      let renderedGap = 0;
      const positionGapHandle = () => {
        const headerBounds = elementOverlayRect(headerElement, compiledSlide);
        const metricsBounds = elementOverlayRect(metricLayout, compiledSlide);
        renderedGap = Math.max(4, startAlong(metricsBounds, "y") - endAlong(headerBounds, "y"));
        placeHandleFromRects(gapHandle, spec, headerBounds, metricsBounds);
        gapHandle.style.setProperty("--pptx-ui-gap-hit-height", `${renderedGap}px`);
      };
      compiledSlide.append(gapHandle);
      positionGapHandle();
      const previousMetricTranslate = metricLayout.style.getPropertyValue("translate");
      const previousMetricTranslatePriority = metricLayout.style.getPropertyPriority("translate");
      const previewGap = (gap: number) => {
        const delta = sectionGapPreviewDelta(sectionGap, gap);
        gapHandle.style.setProperty("--pptx-ui-gap-center-drag", `${delta / 2}px`);
        gapHandle.style.setProperty("--pptx-ui-gap-hit-height", `${Math.max(4, renderedGap + delta)}px`);
        metricLayout.style.setProperty("translate", `0 ${delta}px`, "important");
      };
      const restoreGapPreview = () => {
        gapHandle.style.removeProperty("--pptx-ui-gap-center-drag");
        gapHandle.style.setProperty("--pptx-ui-gap-hit-height", `${renderedGap}px`);
        if (previousMetricTranslate)
          metricLayout.style.setProperty("translate", previousMetricTranslate, previousMetricTranslatePriority);
        else metricLayout.style.removeProperty("translate");
      };
      cleanups.push(
        bindMeasureHandle(gapHandle, spec, previewGap, restoreGapPreview, onSectionGapChange, clampSectionGap),
        () => {
          restoreGapPreview();
          gapHandle.remove();
        },
      );
    }
  }

  const keyDown = (event: KeyboardEvent) => {
    if (!semanticCanvas || sessionLocked || iframeDocument.querySelector("[data-pptx-ui-studio-editing='true']"))
      return;
    const target = event.target as HTMLElement | null;
    if (target?.closest?.(".pptx-ui-gap-handle, .pptx-ui-resize-handle") || target?.isContentEditable) return;
    const nudge = keyboardNudgeDelta(event.key, event.shiftKey);
    if (!nudge || !selectedNodeId || !compiledSlide) return;
    const selected = semanticElements().find((element) => element.dataset.nodeId === selectedNodeId);
    if (selected?.dataset.nodeType === "text") return;
    const hostId = selectedNodeId;
    if (hostId === slideId || readStyle?.(hostId)?.position !== "absolute" || !canPersistFreeform(hostId)) return;
    const host = semanticElements().find((element) => element.dataset.nodeId === hostId);
    if (!host) return;
    event.preventDefault();
    event.stopPropagation();
    const origin = elementOverlayRect(host, compiledSlide);
    const nodes = collectOverlayRects(semanticElements(), compiledSlide);
    const parent = commitParent(hostId, nodes);
    const siblings = nodes.filter(
      (node) => node.id !== hostId && !node.id.startsWith(`${hostId}--`) && node.width > 0 && node.height > 0,
    );
    const raw: FreeformBox = {
      left: origin.left + nudge.dx,
      top: origin.top + nudge.dy,
      width: origin.width,
      height: origin.height,
    };
    const snapped = snapFreeformBox(
      raw,
      siblings,
      { width: compiledSlide.offsetWidth, height: compiledSlide.offsetHeight },
      0,
    );
    commitFreeformBox(hostId, snapped.box, parent);
  };
  iframeDocument.addEventListener("keydown", keyDown);
  cleanups.push(() => iframeDocument.removeEventListener("keydown", keyDown));

  const setSelectedNodeId = (nodeId?: string) => {
    selectedNodeId = nodeId;
    applySelectionMarkers();
    markReorderCards();
    if (!sessionLocked) rebuildSelectionMeasures();
  };

  const sync = (next: Pick<StudioPreviewOverlayOptions, "sectionGap" | "slideId" | "selectedNodeId">) => {
    if (typeof next.sectionGap === "number") sectionGap = next.sectionGap;
    if (typeof next.slideId === "string") slideId = next.slideId;
    if ("selectedNodeId" in next) selectedNodeId = next.selectedNodeId;
    applySelectionMarkers();
    markReorderCards();
    if (!sessionLocked) rebuildSelectionMeasures();
  };

  applySelectionMarkers();
  markReorderCards();
  rebuildSelectionMeasures();

  return {
    style,
    setSelectedNodeId,
    sync,
    hasActiveTextEdit: () => finishActiveEdit !== undefined,
    cancelTextEdit: () => finishActiveEdit?.("cancel"),
    disconnect() {
      cancelActivePointer?.();
      clearGuides();
      for (const cleanup of measureCleanups.splice(0)) cleanup();
      for (const cleanup of cleanups.splice(0)) cleanup();
      clearStudioMarks([
        "data-pptx-ui-studio-selected",
        "data-pptx-ui-studio-context",
        "data-pptx-ui-studio-reorder",
        "data-pptx-ui-studio-dragging",
        "data-pptx-ui-studio-lift",
        "data-pptx-ui-studio-drop-target",
        "data-pptx-ui-studio-editing",
      ]);
      iframeDocument.documentElement.style.removeProperty("--pptx-ui-studio-scale");
      style.remove();
    },
  };
}
