import { afterEach, describe, expect, it } from "vitest";
import { SEMANTIC_CANVAS_STORAGE_KEY, semanticCanvasEnabled } from "./flags";

describe("semantic canvas flag", () => {
  afterEach(() => {
    window.localStorage.removeItem(SEMANTIC_CANVAS_STORAGE_KEY);
  });

  it("defaults on and treats only the string 0 as Alternative A", () => {
    expect(semanticCanvasEnabled()).toBe(true);
    window.localStorage.setItem(SEMANTIC_CANVAS_STORAGE_KEY, "1");
    expect(semanticCanvasEnabled()).toBe(true);
    window.localStorage.setItem(SEMANTIC_CANVAS_STORAGE_KEY, "0");
    expect(semanticCanvasEnabled()).toBe(false);
  });
});
