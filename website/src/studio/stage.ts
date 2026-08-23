export const EDITOR_STAGE_HASH = "#editor";

export function studioRuntimePresent(win: Window = window): boolean {
  return Boolean(win.__PPTX_UI_STUDIO__?.token);
}

export function editorStageActive(hash: string = typeof window === "undefined" ? "" : window.location.hash): boolean {
  return hash === EDITOR_STAGE_HASH;
}

export function shouldEnterStudioStage(hash: string, runtimePresent: boolean): boolean {
  return runtimePresent && (hash === "" || hash === "#");
}

/** Hosted `pnpm studio` opens the full-viewport stage. Marketing hashes stay put. */
export function enterStudioStageIfHosted(win: Window = window): boolean {
  if (shouldEnterStudioStage(win.location.hash, studioRuntimePresent(win))) {
    win.history.replaceState(null, "", `${win.location.pathname}${win.location.search}${EDITOR_STAGE_HASH}`);
    return true;
  }
  return editorStageActive(win.location.hash);
}
