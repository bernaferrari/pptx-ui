import { describe, expect, it } from "vitest";
import { inspectDeckSpecFile } from "./deckspec-import";
import { serializeDeckSpec } from "./serialization";
import { studioTestDocument } from "./test-fixture";

describe("DeckSpec file inspection", () => {
  it("validates and summarizes a lossless DeckSpec before import", async () => {
    const document = studioTestDocument();
    const result = await inspectDeckSpecFile(
      new File([serializeDeckSpec(document)], "board.pptx-ui.json", { type: "application/json" }),
      "portrait",
    );
    expect(result.document).toEqual(document);
    expect(result.revision).toBe(document.provenance.revision);
    expect(result.slideCount).toBe(2);
    expect(result.nodeCount).toBe(Object.keys(document.structure.nodes).length);
    expect(result.target).toBe("portrait");
  });

  it("rejects corrupt JSON, wrong schema, bad graphs, revision mismatch, and oversized input", async () => {
    const document = studioTestDocument();
    await expect(inspectDeckSpecFile(new File(["{"], "broken.json"), "wide")).rejects.toThrow(/JSON is invalid/u);
    await expect(
      inspectDeckSpecFile(new File([JSON.stringify({ ...document, schemaVersion: 2 })], "future.json"), "wide"),
    ).rejects.toThrow(/valid DeckSpec graph/u);
    await expect(
      inspectDeckSpecFile(
        new File(
          [JSON.stringify({ ...document, structure: { ...document.structure, rootId: "missing" } })],
          "graph.json",
        ),
        "wide",
      ),
    ).rejects.toThrow(/valid DeckSpec graph/u);
    await expect(
      inspectDeckSpecFile(
        new File(
          [JSON.stringify({ ...document, provenance: { ...document.provenance, revision: "fnv1a64:dead" } })],
          "mismatch.json",
        ),
        "wide",
      ),
    ).rejects.toThrow(/revision mismatch/u);
    await expect(inspectDeckSpecFile(new File(["{}"], "deck.txt"), "wide")).rejects.toThrow(/Choose a .json/u);
    const oversized = { name: "huge.json", size: 5 * 1024 * 1024 + 1 } as File;
    await expect(inspectDeckSpecFile(oversized, "wide")).rejects.toThrow(/5 MiB/u);
  });
});
