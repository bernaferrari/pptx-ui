import { describe, expect, it, vi } from "vitest";
import { EDITOR_STAGE_HASH, editorStageActive, enterStudioStageIfHosted, shouldEnterStudioStage } from "./stage";

describe("studio stage", () => {
  it("enters the editor stage only when the local compiler injected a runtime and the hash is empty", () => {
    expect(shouldEnterStudioStage("", true)).toBe(true);
    expect(shouldEnterStudioStage("#", true)).toBe(true);
    expect(shouldEnterStudioStage(EDITOR_STAGE_HASH, true)).toBe(false);
    expect(shouldEnterStudioStage("#workflow", true)).toBe(false);
    expect(shouldEnterStudioStage("", false)).toBe(false);
    expect(shouldEnterStudioStage("#", false)).toBe(false);
  });

  it("treats #editor as the only active stage hash", () => {
    expect(editorStageActive("#editor")).toBe(true);
    expect(editorStageActive("#Editor")).toBe(false);
    expect(editorStageActive("")).toBe(false);
    expect(editorStageActive("#workflow")).toBe(false);
  });

  it("replaces an empty hash with #editor when the hosted runtime is present", () => {
    const replaceState = vi.fn();
    const win = {
      __PPTX_UI_STUDIO__: { token: "studio-token" },
      location: { hash: "", pathname: "/", search: "" },
      history: { replaceState },
    } as unknown as Window;
    expect(enterStudioStageIfHosted(win)).toBe(true);
    expect(replaceState).toHaveBeenCalledWith(null, "", "/#editor");
  });
});
