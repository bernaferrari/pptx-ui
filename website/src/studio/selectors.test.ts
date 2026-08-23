import { describe, expect, it } from "vitest";
import { applyDeckPatch } from "@pptx-ui/core";
import { createSetTextPatch } from "./patches";
import {
  ancestorIds,
  boundText,
  childrenOf,
  editableTextNodes,
  nearestSurvivingNodeId,
  nodeById,
  parentIndex,
  slides,
} from "./selectors";
import { studioTestDocument } from "./test-fixture";

describe("DeckSpec selectors", () => {
  it("derives ordered slides and bound titles from the semantic graph", () => {
    const document = studioTestDocument();
    expect(slides(document).map((slide) => [slide.node.id, slide.title])).toEqual([
      ["slide-one", "A semantic first slide"],
      ["slide-two", "Second slide"],
    ]);
    expect(childrenOf(document, "deck").map((node) => node.id)).toEqual(["slide-one", "slide-two"]);
    expect(boundText(document, "slide-one--metric-revenue--value")).toBe("$4.2M");
    expect(editableTextNodes(document, "slide-one").map((node) => node.id)).toContain("slide-one--header--title");
  });

  it("indexes parents and finds the nearest surviving semantic ancestor", () => {
    const document = studioTestDocument();
    expect(parentIndex(document).get("slide-one--header--title")).toEqual({
      parentId: "slide-one--header",
      index: 1,
    });
    expect(ancestorIds(document, "slide-one--header--title")).toEqual(["slide-one--header", "slide-one", "deck"]);

    const next = applyDeckPatch(document, createSetTextPatch(document, "slide-one--header--title", "Changed")).document;
    expect(nearestSurvivingNodeId(document, next, "slide-one--header--title")).toBe("slide-one--header--title");
    expect(nodeById(next, "slide-one--header--title")).toBeDefined();
  });
});
