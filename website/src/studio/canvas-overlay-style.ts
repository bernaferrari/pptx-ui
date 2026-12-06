import { RESIZE_HIT_SLOP, STUDIO_INK } from "./canvas-geometry";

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
