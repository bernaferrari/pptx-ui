export const SEMANTIC_CANVAS_STORAGE_KEY = "pptx-ui.studio.semanticCanvas";
export const FLOW_BANNER_STORAGE_KEY = "pptx-ui.studio.flowBannerDismissed";

export function semanticCanvasEnabled(): boolean {
  if (typeof window === "undefined") return true;
  try {
    return window.localStorage.getItem(SEMANTIC_CANVAS_STORAGE_KEY) !== "0";
  } catch {
    return true;
  }
}

export function flowBannerDismissed(): boolean {
  if (typeof window === "undefined") return false;
  try {
    return window.localStorage.getItem(FLOW_BANNER_STORAGE_KEY) === "1";
  } catch {
    return false;
  }
}

export function dismissFlowBanner(): void {
  if (typeof window === "undefined") return;
  try {
    window.localStorage.setItem(FLOW_BANNER_STORAGE_KEY, "1");
  } catch {
    // Private mode can refuse localStorage; the banner is one-shot per session then.
  }
}
