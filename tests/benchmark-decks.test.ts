import test from "node:test";
import assert from "node:assert/strict";
import { compile } from "@pptx-ui/core";
import { YogaLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "pptx-ui/text";
import { MULTILINGUAL_SAMPLES, denseDeck, multilingualDeck } from "../scripts/benchmark-decks.ts";

const problems = (diagnostics: readonly { severity: string; code: string; nodeId?: string; message: string }[]) =>
  diagnostics
    .filter((item) => item.severity !== "info")
    .map((item) => `${item.code} ${item.nodeId ?? ""}: ${item.message}`);

for (const [name, measurer] of [
  ["heuristic", () => new HeuristicTextMeasurer()],
  ["skia", () => new SkiaTextMeasurer()],
] as const) {
  test(`benchmark decks compile without errors, warnings or overflow (${name} text)`, async () => {
    const layoutEngine = await YogaLayoutEngine.create();
    for (const deck of [denseDeck(), multilingualDeck()]) {
      const result = compile(deck, { layoutEngine, textMeasurer: measurer() });
      assert.equal(result.stats.overflowCount, 0);
      assert.deepEqual(problems(result.diagnostics), []);
    }
  });
}

test("multilingual deck covers every sample and marks RTL paragraphs", async () => {
  const result = compile(multilingualDeck(), {
    layoutEngine: await YogaLayoutEngine.create(),
    textMeasurer: new HeuristicTextMeasurer(),
  });
  assert.equal(result.deck.slides.length, MULTILINGUAL_SAMPLES.length);
  const directions = result.deck.slides.map((slide) => slide.nodes[0]?.text?.direction ?? "ltr");
  assert.deepEqual(
    directions,
    MULTILINGUAL_SAMPLES.map((sample) => (/^(ar|he)/u.test(sample.language) ? "rtl" : "ltr")),
  );
});
