import { describe, expect, it } from "vitest";
import {
  clampSectionGap,
  clientToSlide,
  decideInlineTextEdit,
  directContainedChildren,
  FREEFORM_SNAP_THRESHOLD,
  frameOverflowsTarget,
  freeformWriteSurvivesTargetCompose,
  gapOverlayChrome,
  inferLayoutAxis,
  isMetricCardNodeId,
  keyboardNudgeDelta,
  measuresForSelection,
  measureWriteSurvivesTargetCompose,
  metricCardIdAtClientPoint,
  metricCardIdFromHit,
  metricContextId,
  NUDGE_DISTANCE,
  NUDGE_DISTANCE_SHIFT,
  nodesInMetricCard,
  nodesInSemanticGroup,
  documentParentOrigin,
  parentRelativeBox,
  pointerClientInIframe,
  resizeAnchorLabel,
  resizeHitInset,
  resizeNudgeDelta,
  overlayRectRight,
  resolvePlaceableHostId,
  paddingMeasures,
  passedReorderThreshold,
  reorderPreviewDelta,
  resizeAnchorsForBox,
  resizeBoxByAnchor,
  RESIZE_HIT_SLOP,
  sectionGapFromPointerDelta,
  sectionGapPreviewDelta,
  setGapOverlayChrome,
  siblingGapMeasures,
  smallestContainingParent,
  snapEvenSpacing,
  snapFreeformBox,
  snapResizeBox,
  snapThresholdInSlide,
  stylePatchForFreeform,
  stylePatchForMeasure,
  survivesCompose,
  STUDIO_INK,
  STUDIO_PREVIEW_OVERLAY_CSS,
  type OverlayRect,
} from "./canvas-overlay";

function rect(id: string, left: number, top: number, width: number, height: number): OverlayRect {
  return { id, left, top, width, height };
}

describe("studio canvas overlay helpers", () => {
  it("snaps and clamps section gaps to even points between 8 and 48", () => {
    expect(clampSectionGap(22)).toBe(22);
    expect(clampSectionGap(7)).toBe(8);
    expect(clampSectionGap(49)).toBe(48);
    expect(clampSectionGap(23)).toBe(24);
    expect(sectionGapFromPointerDelta(22, 12)).toBe(34);
    expect(sectionGapPreviewDelta(22, 34)).toBe(12);
  });

  it("keeps measurement chrome idle until hover, focus, or drag", () => {
    expect(gapOverlayChrome({ hover: false, focus: false, dragging: false })).toBe("idle");
    expect(gapOverlayChrome({ hover: true, focus: false, dragging: false })).toBe("visible");
    expect(gapOverlayChrome({ hover: false, focus: true, dragging: false })).toBe("visible");
    expect(gapOverlayChrome({ hover: false, focus: false, dragging: true })).toBe("visible");

    const handle = document.createElement("div");
    const band = document.createElement("span");
    band.className = "pptx-ui-gap-band";
    const label = document.createElement("span");
    label.className = "pptx-ui-gap-label";
    handle.append(band, label);

    setGapOverlayChrome(handle, { hover: false, focus: false, dragging: false });
    expect(handle).not.toHaveAttribute("data-hover");
    expect(handle).not.toHaveAttribute("data-focus");
    expect(handle).not.toHaveAttribute("data-dragging");
    expect(handle).not.toHaveAttribute("data-gap-chrome");
    expect(band.hidden).toBe(true);
    expect(label.hidden).toBe(true);

    setGapOverlayChrome(handle, { hover: true, focus: false, dragging: false });
    expect(handle).toHaveAttribute("data-hover");
    expect(handle).toHaveAttribute("data-gap-chrome", "true");
    expect(band.hidden).toBe(false);
    expect(label.hidden).toBe(false);
  });

  it("commits trimmed canvas text and treats cancel or unchanged blur as a no-op", () => {
    expect(decideInlineTextEdit("Title", "Canvas title", "commit")).toEqual({ kind: "commit", text: "Canvas title" });
    expect(decideInlineTextEdit("Title", "  Title  ", "commit")).toEqual({ kind: "noop" });
    expect(decideInlineTextEdit("Title", "Title", "commit")).toEqual({ kind: "noop" });
    expect(decideInlineTextEdit("Title", "Changed", "cancel")).toEqual({ kind: "noop" });
  });

  it("identifies metric cards and their nested context", () => {
    expect(metricContextId("slide-one--metric-revenue--value")).toBe("slide-one--metric-revenue");
    expect(isMetricCardNodeId("slide-one--metric-revenue")).toBe(true);
    expect(isMetricCardNodeId("slide-one--metric-revenue--value")).toBe(false);
    expect(isMetricCardNodeId("slide-one--metric-grid")).toBe(false);
  });

  it("forces idle measurement chrome out of paint even when overlay styles set display", () => {
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(
      /\.pptx-ui-gap-band\[hidden\],\s*\.pptx-ui-gap-label\[hidden\]\s*\{\s*display:\s*none\s*!important/u,
    );
  });

  it("uses one system-blue ink and never paints idle chrome or borrowed plugin colors", () => {
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toContain(STUDIO_INK);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/outline:\s*1px solid #0A84FF/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/caret-color:\s*#0A84FF/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/font-variant-numeric:\s*tabular-nums/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/min-width:\s*2ch/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/\[data-node-type="text"\]/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(
      /html\[data-pptx-ui-semantic-canvas="true"\] \[data-node-type="text"\]/u,
    );
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/cursor:\s*text/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(
      /html\[data-pptx-ui-semantic-canvas="true"\] \[data-pptx-ui-studio-reorder="true"\]/u,
    );
    expect(STUDIO_PREVIEW_OVERLAY_CSS).not.toMatch(/#176b68|#ff2d92|#6657d9/iu);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).not.toMatch(/transition:\s*all/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/\[data-pptx-ui-studio-lift="true"\]\s*\{\s*z-index:\s*24/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).not.toMatch(/\[data-pptx-ui-studio-lift="true"\][^}]*box-shadow/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).not.toMatch(/z-index:\s*9999/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/prefers-reduced-motion:\s*reduce/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/height:\s*44px/u);
  });

  it("discovers sibling gaps and padding from flattened auto-layout frames", () => {
    const parent = rect("row", 0, 0, 220, 80);
    const first = rect("card-a", 10, 10, 80, 60);
    const second = rect("card-b", 130, 10, 80, 60);
    expect(inferLayoutAxis([first, second])).toBe("x");
    expect(directContainedChildren(parent, [parent, first, second]).map((item) => item.id)).toEqual([
      "card-a",
      "card-b",
    ]);
    expect(smallestContainingParent(first, [parent, first, second])?.id).toBe("row");
    expect(siblingGapMeasures(parent, [first, second], "x")).toEqual([
      expect.objectContaining({ kind: "gap", targetId: "row", beforeId: "card-a", afterId: "card-b", value: 40 }),
    ]);
    expect(paddingMeasures(parent, [first, second], { padding: 10 })).toEqual([
      expect.objectContaining({ kind: "padding", edge: "top", value: 10 }),
      expect.objectContaining({ kind: "padding", edge: "right", value: 10 }),
      expect.objectContaining({ kind: "padding", edge: "bottom", value: 10 }),
      expect.objectContaining({ kind: "padding", edge: "left", value: 10 }),
    ]);
    expect(overlayRectRight(second)).toBe(210);
    const selected = measuresForSelection("card-a", [parent, first, second], "slide-one", () => ({
      padding: 10,
      gap: 16,
    }));
    expect(selected.some((measure) => measure.kind === "gap" && measure.targetId === "row")).toBe(true);
    expect(selected.some((measure) => measure.kind === "padding" && measure.targetId === "row")).toBe(true);
    expect(measuresForSelection(undefined, [parent, first, second], "slide-one")).toEqual([]);
  });

  it("keeps the compiled header-metrics band on the existing slide gap path", () => {
    const slide = rect("slide-one", 0, 0, 200, 200);
    const header = rect("slide-one--header", 20, 20, 160, 40);
    const metrics = rect("slide-one--metrics--layout-wide", 20, 82, 160, 80);
    const selected = measuresForSelection("slide-one", [slide, header, metrics], "slide-one");
    expect(selected.some((measure) => measure.beforeId === "slide-one--header")).toBe(false);
  });

  it("builds semantic style patches from a dragged measure without inventing a layout model", () => {
    expect(stylePatchForMeasure("gap", 23)).toEqual({ gap: 24 });
    expect(stylePatchForMeasure("gap", 5)).toEqual({ gap: 6 });
    expect(stylePatchForMeasure("padding", 18, "top", 22)).toEqual({ padding: [18, 22, 22, 22] });
    expect(stylePatchForMeasure("padding", 30, "right", [8, 10, 12, 14])).toEqual({ padding: [8, 30, 12, 14] });
    expect(snapEvenSpacing(5)).toBe(6);
    expect(clampSectionGap(5)).toBe(8);
  });

  it("hides Metric Grid writes that target composition will discard", () => {
    expect(
      measureWriteSurvivesTargetCompose({
        nodeId: "studio-metrics",
        kind: "gap",
        nodeType: "slide",
        slideHasMetricGrid: true,
      }),
    ).toBe(true);
    expect(
      measureWriteSurvivesTargetCompose({
        nodeId: "studio-metrics",
        kind: "padding",
        nodeType: "slide",
        slideHasMetricGrid: true,
      }),
    ).toBe(false);
    expect(
      measureWriteSurvivesTargetCompose({
        nodeId: "studio-metrics--header",
        kind: "gap",
        nodeType: "box",
        slideHasMetricGrid: true,
      }),
    ).toBe(false);
    expect(
      measureWriteSurvivesTargetCompose({
        nodeId: "studio-metrics--metrics--layout-wide",
        kind: "gap",
        patternRole: "pptx-ui.pattern/metric-grid@1",
        slideHasMetricGrid: true,
      }),
    ).toBe(false);
    expect(
      measureWriteSurvivesTargetCompose({
        nodeId: "studio-metrics--metric-revenue",
        kind: "padding",
        slideHasMetricGrid: true,
      }),
    ).toBe(false);
    expect(
      measureWriteSurvivesTargetCompose({
        nodeId: "slide-one--metric-revenue",
        kind: "padding",
        slideHasMetricGrid: false,
      }),
    ).toBe(true);
  });

  it("resolves a flattened metric card from a child id or a client hit", () => {
    expect(
      metricCardIdFromHit("slide-one--metric-retention--value", [
        "slide-one--metric-revenue",
        "slide-one--metric-retention",
      ]),
    ).toBe("slide-one--metric-retention");
    expect(metricCardIdFromHit("slide-one--header--title", ["slide-one--metric-revenue"])).toBeUndefined();
    expect(clientToSlide(180, 80, 2)).toBe(200);
    const frame = document.createElement("iframe");
    document.body.append(frame);
    frame.getBoundingClientRect = () =>
      ({
        left: 80,
        top: 40,
        right: 580,
        bottom: 321,
        width: 500,
        height: 281,
        x: 80,
        y: 40,
        toJSON() {
          return this;
        },
      }) as DOMRect;
    expect(pointerClientInIframe({ clientX: 200, clientY: 80, view: window }, frame)).toEqual({ x: 120, y: 40 });
    expect(pointerClientInIframe({ clientX: 180, clientY: 80 }, frame)).toEqual({ x: 180, y: 80 });
    frame.remove();
    const card = document.createElement("section");
    card.dataset.nodeId = "slide-one--metric-revenue";
    const value = document.createElement("strong");
    value.dataset.nodeId = "slide-one--metric-revenue--value";
    const other = document.createElement("strong");
    other.dataset.nodeId = "slide-one--metric-retention--value";
    expect(nodesInMetricCard("slide-one--metric-revenue", [card, value, other])).toEqual([card, value]);
    const header = document.createElement("section");
    header.dataset.nodeId = "slide-one--header";
    const title = document.createElement("h1");
    title.dataset.nodeId = "slide-one--header--title";
    expect(nodesInSemanticGroup("slide-one--header", [card, header, title])).toEqual([header, title]);
    expect(
      resolvePlaceableHostId(
        "slide-one--header--title",
        ["slide-one", "slide-one--header", "slide-one--header--title"],
        "slide-one",
      ),
    ).toBe("slide-one--header");
    expect(
      resolvePlaceableHostId(
        "slide-one--metric-revenue--value",
        ["slide-one", "slide-one--metric-revenue", "slide-one--metric-revenue--value"],
        "slide-one",
      ),
    ).toBe("slide-one--metric-revenue");
    expect(
      resolvePlaceableHostId("slide-one--header--title", ["slide-one", "slide-one--header--title"], "slide-one"),
    ).toBe("slide-one--header--title");
    expect(
      metricCardIdAtClientPoint(120, 70, [
        { id: "slide-one--metric-revenue", left: 100, top: 60, right: 140, bottom: 120 },
        { id: "slide-one--metric-retention", left: 160, top: 60, right: 200, bottom: 120 },
      ]),
    ).toBe("slide-one--metric-revenue");
  });

  it("lifts a card along the auto-layout axis and shifts siblings to the insert slot", () => {
    expect(passedReorderThreshold(3, 0)).toBe(false);
    expect(passedReorderThreshold(4, 0)).toBe(true);
    const preview = reorderPreviewDelta(0, 140, 40, [40, 140], [60, 60], 20);
    expect(preview.sourceDelta).toBe(100);
    expect(preview.dropIndex).toBe(1);
    expect(preview.shifts[1]).toBe(-80);
  });

  it("writes absolute left/top/width/height that compose can keep and does not reuse the section-gap clamp", () => {
    expect(stylePatchForFreeform({ left: 81.4, top: 20.2, width: 120.6, height: 40.4 })).toEqual({
      position: "absolute",
      left: 81,
      top: 20,
      width: 121,
      height: 40,
      flexGrow: 0,
      flexShrink: 0,
      allowOverlap: true,
    });
    expect(stylePatchForFreeform({ left: 81.4, top: 20.2, width: 120.6, height: 40.4 })).not.toHaveProperty(
      "allowOutside",
    );
    expect(parentRelativeBox({ left: 120, top: 80, width: 40, height: 20 }, { left: 40, top: 20 })).toEqual({
      left: 80,
      top: 60,
      width: 40,
      height: 20,
    });
    expect(
      documentParentOrigin(
        "slide-one--metric-revenue",
        "slide-one",
        (id) => (id === "slide-one--metric-revenue" ? "slide-one--metrics" : undefined),
        [
          rect("slide-one", 0, 0, 400, 300),
          rect("slide-one--metrics", 20, 16, 80, 80),
          rect("slide-one--metric-revenue", 140, 160, 40, 40),
        ],
      ),
    ).toEqual({ left: 20, top: 16 });
    expect(
      documentParentOrigin("slide-one--header", "slide-one", () => "slide-one", [rect("slide-one", 0, 0, 400, 300)]),
    ).toBeUndefined();
    const portraitParents = (id: string) =>
      id === "studio-metrics--metric-revenue"
        ? "studio-metrics--metrics-row-1--layout-portrait"
        : id === "studio-metrics--metrics-row-1--layout-portrait"
          ? "studio-metrics--metrics--layout-portrait"
          : id === "studio-metrics--metrics--layout-portrait"
            ? "studio-metrics"
            : undefined;
    expect(
      documentParentOrigin("studio-metrics--metric-revenue", "studio-metrics", portraitParents, [
        rect("studio-metrics", 0, 0, 540, 960),
        rect("studio-metrics--metrics--layout-portrait", 36, 200, 468, 600),
        rect("studio-metrics--metric-revenue", 50, 220, 200, 180),
      ]),
    ).toEqual({ left: 36, top: 200 });
    expect(
      documentParentOrigin(
        "studio-metrics--metric-revenue",
        "studio-metrics",
        (id) => (id === "studio-metrics--metric-revenue" ? "studio-metrics--metrics--layout-wide" : "studio-metrics"),
        [
          rect("studio-metrics", 0, 0, 540, 960),
          rect("studio-metrics--metrics--layout-portrait", 36, 200, 468, 600),
          rect("studio-metrics--metric-revenue", 50, 220, 200, 180),
        ],
      ),
    ).toBeUndefined();
    expect(survivesCompose("place", { nodeId: "studio-metrics--metric-revenue", nodeType: "box" })).toBe(false);
    expect(
      survivesCompose("place", { nodeId: "studio-metrics--metric-revenue", nodeType: "box", position: "absolute" }),
    ).toBe(true);
    expect(survivesCompose("place", { nodeId: "studio-metrics--header--title", nodeType: "text" })).toBe(false);
    expect(
      survivesCompose("place", { nodeId: "studio-metrics--header--title", nodeType: "text", position: "absolute" }),
    ).toBe(true);
    expect(
      survivesCompose("place", {
        nodeId: "studio-metrics--metrics--layout-wide",
        patternRole: "pptx-ui.pattern/metric-grid@1",
        position: "absolute",
      }),
    ).toBe(false);
    expect(survivesCompose("place", { nodeId: "studio-metrics--metrics--layout-portrait", position: "absolute" })).toBe(
      false,
    );
    expect(survivesCompose("place", { nodeId: "studio-metrics", nodeType: "slide", position: "absolute" })).toBe(false);
    expect(survivesCompose("return-to-flow", { nodeId: "studio-metrics--metric-revenue", position: "absolute" })).toBe(
      true,
    );
    expect(freeformWriteSurvivesTargetCompose({ nodeId: "studio-metrics--metric-revenue", nodeType: "box" })).toBe(
      false,
    );
    expect(frameOverflowsTarget({ x: 700, y: 80, width: 120, height: 80 }, { width: 540, height: 960 })).toBe(true);
    expect(frameOverflowsTarget({ x: 480, y: 80, width: 80, height: 40 }, { width: 540, height: 960 })).toBe(true);
    expect(frameOverflowsTarget({ x: 20, y: 80, width: 80, height: 40 }, { width: 540, height: 960 })).toBe(false);
    expect(clampSectionGap(5)).toBe(8);
    expect(stylePatchForFreeform({ left: 5, top: 5, width: 40, height: 20 }).left).toBe(5);
  });

  it("snaps a dragged box to slide and sibling edges and nudges by 1 or 10 points", () => {
    const snapped = snapFreeformBox(
      { left: 3, top: 12, width: 40, height: 20 },
      [{ left: 120, top: 10, width: 40, height: 20 }],
      { width: 200, height: 100 },
      FREEFORM_SNAP_THRESHOLD,
    );
    expect(snapped.box.left).toBe(0);
    expect(snapped.guides).toContainEqual(expect.objectContaining({ axis: "x", position: 0 }));
    const sibling = snapFreeformBox(
      { left: 118, top: 50, width: 40, height: 20 },
      [{ left: 120, top: 80, width: 40, height: 20 }],
      { width: 400, height: 200 },
    );
    expect(sibling.box.left).toBe(120);
    expect(keyboardNudgeDelta("ArrowRight", false)).toEqual({ dx: NUDGE_DISTANCE, dy: 0 });
    expect(keyboardNudgeDelta("ArrowUp", true)).toEqual({ dx: 0, dy: -NUDGE_DISTANCE_SHIFT });
    expect(keyboardNudgeDelta("Enter", false)).toBeUndefined();
  });

  it("resizes from the opposite origin and keeps mid-edge handles on large boxes", () => {
    expect(resizeAnchorsForBox({ left: 0, top: 0, width: 80, height: 40 })).toEqual([
      "n",
      "ne",
      "e",
      "se",
      "s",
      "sw",
      "w",
      "nw",
    ]);
    expect(resizeAnchorsForBox({ left: 0, top: 0, width: 16, height: 16 })).toEqual(["ne", "se", "sw", "nw"]);
    expect(resizeBoxByAnchor({ left: 40, top: 20, width: 80, height: 40 }, "se", 10, 6)).toEqual({
      left: 40,
      top: 20,
      width: 90,
      height: 46,
    });
    expect(resizeBoxByAnchor({ left: 40, top: 20, width: 80, height: 40 }, "nw", 10, 6)).toEqual({
      left: 50,
      top: 26,
      width: 70,
      height: 34,
    });
    expect(
      snapResizeBox({ left: 40, top: 20, width: 82, height: 40 }, "e", [{ left: 120, top: 0, width: 20, height: 20 }], {
        width: 400,
        height: 200,
      }).box,
    ).toEqual({ left: 40, top: 20, width: 80, height: 40 });
    expect(resizeNudgeDelta("se", "ArrowRight", false)).toEqual({ dx: NUDGE_DISTANCE, dy: 0 });
    expect(resizeNudgeDelta("e", "ArrowDown", false)).toBeUndefined();
    expect(resizeAnchorLabel("se")).toBe("bottom-right");
    expect(resizeHitInset(1)).toBe(Math.ceil((RESIZE_HIT_SLOP - 7) / 2));
    expect(resizeHitInset(2)).toBeGreaterThan(resizeHitInset(1));
    expect(snapThresholdInSlide(2)).toBe(FREEFORM_SNAP_THRESHOLD * 2);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/\.pptx-ui-resize-handle::before/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/--pptx-ui-resize-hit-inset/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toMatch(/\.pptx-ui-guide/u);
    expect(STUDIO_PREVIEW_OVERLAY_CSS).toContain(STUDIO_INK);
  });
});
