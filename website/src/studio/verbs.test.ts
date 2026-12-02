import { describe, expect, it } from "vitest";
import { createPlacePatch, createReorderPatch, createReturnToFlowPatch } from "./patches";
import { studioTestDocument } from "./test-fixture";
import { generatedTsxReasonForPatch, verbToPatch, writebackClass, writebackReason } from "./verbs";

describe("studio canvas verbs", () => {
  it("classifies geometry and style as generated TSX and reorder as a pattern adapter", () => {
    const document = studioTestDocument();
    expect(writebackClass(document, { type: "select", nodeId: "slide-one" })).toBe("none");
    expect(writebackClass(document, { type: "reorder", sourceId: "a", targetId: "b" })).toBe("pattern-adapter");
    expect(writebackClass(document, { type: "set-text", nodeId: "slide-one--metric-revenue--value", text: "1" })).toBe(
      "pattern-adapter",
    );
    expect(
      writebackClass(document, {
        type: "place",
        nodeId: "slide-one--header",
        box: { left: 1, top: 1, width: 10, height: 10 },
      }),
    ).toBe("generated-tsx");
    expect(
      writebackReason({ type: "place", nodeId: "slide-one--header", box: { left: 1, top: 1, width: 10, height: 10 } }),
    ).toBe("ABSOLUTE_GEOMETRY");
    expect(writebackReason({ type: "return-to-flow", nodeId: "slide-one--header" })).toBe("RETURN_TO_FLOW");
    expect(writebackReason({ type: "set-gap", nodeId: "slide-one", gap: 24 })).toBe("STYLE_OBJECT");
  });

  it("writes back the snapshot style object without stripping keys", () => {
    const document = studioTestDocument();
    const patch = createReturnToFlowPatch(document, "slide-one--header", { height: 42, gap: 12 });
    expect(patch.operations[0]).toEqual(
      expect.objectContaining({
        type: "set-props",
        targetId: "slide-one--header",
        props: { style: { height: 42, gap: 12 } },
      }),
    );
    expect(generatedTsxReasonForPatch(patch)).toBe("RETURN_TO_FLOW");
    expect(() => verbToPatch(document, { type: "return-to-flow", nodeId: "slide-one--header" })).toThrow(
      /PlacementMemory/u,
    );
  });

  it("centralizes reorder and place composers", () => {
    const document = studioTestDocument();
    expect(() => createReorderPatch(document, "slide-one--metric-revenue", "missing")).toThrow(/siblings/u);
    const place = createPlacePatch(document, "slide-one--header", { left: 12, top: 8, width: 40, height: 20 });
    expect(generatedTsxReasonForPatch(place)).toBe("ABSOLUTE_GEOMETRY");
    expect(place.operations[0]).toEqual(
      expect.objectContaining({
        type: "set-props",
        targetId: "slide-one--header",
      }),
    );
  });
});
