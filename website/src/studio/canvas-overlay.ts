import {
  SECTION_GAP_MIN,
  SECTION_GAP_MAX,
  SECTION_GAP_STEP,
  FREEFORM_SNAP_THRESHOLD,
  FREEFORM_MIN_SIZE,
  type InlineTextEditAction,
  type MeasureAxis,
  type ResizeHandleAnchor,
  type OverlayRect,
  type FreeformBox,
  type SnapGuide,
  type MeasureSpec,
  type StudioPreviewOverlayOptions,
  type StudioPreviewOverlay,
  clampSectionGap,
  snapEvenSpacing,
  sectionGapPreviewDelta,
  clientToSlide,
  pointerClientInIframe,
  nodesInSemanticGroup,
  nodesInMetricCard,
  setGapOverlayChrome,
  decideInlineTextEdit,
  metricContextId,
  isMetricCardNodeId,
  metricCardIdFromHit,
  resolvePlaceableHostId,
  metricCardIdAtClientPoint,
  isComposedAutoLayoutId,
  freeformWriteSurvivesTargetCompose,
  stylePatchForFreeform,
  parentRelativeBox,
  documentParentOrigin,
  resizeHitInset,
  snapThresholdInSlide,
  slidePointFromClient,
  resizeAnchorsForBox,
  resizeBoxByAnchor,
  snapFreeformBox,
  snapResizeBox,
  resizeNudgeDelta,
  resizeAnchorLabel,
  keyboardNudgeDelta,
  passedReorderThreshold,
  overlayRectRight,
  overlayRectBottom,
  rectContains,
  smallestContainingParent,
  inferLayoutAxis,
  stylePatchForMeasure,
  measuresForSelection,
  reorderDropTargetIndex,
  reorderPreviewDelta,
  startAlong,
  endAlong,
  centerAlong,
} from "./canvas-geometry";
import { STUDIO_PREVIEW_OVERLAY_CSS } from "./canvas-overlay-style";
export * from "./canvas-geometry";
export { STUDIO_PREVIEW_OVERLAY_CSS } from "./canvas-overlay-style";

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
