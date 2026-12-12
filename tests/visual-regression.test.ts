import test from "node:test";
import assert from "node:assert/strict";
import sharp from "sharp";
import { compilePresentation } from "pptx-ui";
import { Box, Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { VISUAL_DECKS, compareBaselines, compareImages, renderLayoutSlides } from "../scripts/visual-regression.ts";

async function renderCard(options: { title?: string; cardColor?: string; gap?: number } = {}) {
  const deck = Deck({
    id: "visual-probe",
    layout: { width: 960, height: 540 },
    children: Slide({
      id: "probe",
      title: "Probe",
      style: { gap: options.gap ?? 24 },
      children: [
        Text({ id: "probe-title", role: "title", children: options.title ?? "Every mix grew better under cover" }),
        Box({
          id: "probe-card",
          style: { height: 220, backgroundColor: options.cardColor ?? "E8F1FF", padding: 24 },
          children: Text({
            id: "probe-body",
            children: "Covered benches held moisture through the dry weeks of July.",
          }),
        }),
      ],
    }),
  });
  const compiled = await compilePresentation(deck, { layout: "yoga", text: "heuristic" });
  const [slide] = await renderLayoutSlides(compiled.deck);
  return slide!.png;
}

test("example decks match their approved visual baselines", async () => {
  const results = await compareBaselines(VISUAL_DECKS);
  const failed = results.filter((result) => !result.passed);
  assert.ok(results.length >= 15, `expected the example slides, got ${results.length}`);
  assert.deepEqual(
    failed.map((result) => `${result.deck}/${result.slideId}: ${result.detail}`),
    [],
    "Slides changed. Inspect artifacts/visual-diff/ and run `pnpm visual:update` if intended.",
  );
});

test("strict comparison catches one changed letter, a 2pt shift and a subtle recolor", async () => {
  const base = await renderCard();
  assert.equal((await compareImages(base, await renderCard(), "strict")).passed, true);
  for (const change of [{ title: "Every mix grew better under covers" }, { gap: 26 }, { cardColor: "E0ECFF" }]) {
    const result = await compareImages(base, await renderCard(change), "strict");
    assert.equal(result.passed, false, `${JSON.stringify(change)}: ${result.detail}`);
  }
});

test("tolerant comparison ignores edge anti-aliasing but catches moved and recolored regions", async () => {
  const base = await renderCard();
  // A slight blur stands in for another platform's anti-aliasing of the same glyphs.
  const softened = await sharp(base).blur(0.8).png().toBuffer();
  const noise = await compareImages(base, softened, "tolerant");
  assert.equal(noise.passed, true, noise.detail);
  assert.equal((await compareImages(base, softened, "strict")).passed, false);
  for (const change of [{ gap: 28 }, { cardColor: "E0ECFF" }]) {
    const result = await compareImages(base, await renderCard(change), "tolerant");
    assert.equal(result.passed, false, `${JSON.stringify(change)}: ${result.detail}`);
  }
});

test("reviewed Linux render only applies to its approved canonical slide", async () => {
  const { readFile } = await import("node:fs/promises");
  const { join } = await import("node:path");
  const { BASELINE_DIRECTORY, platformBaseline } = await import("../scripts/visual-regression.ts");
  const path = join(BASELINE_DIRECTORY, "metrics-deck", "metrics-deck--adoption.png");
  const canonical = await readFile(path);
  const alternate = await platformBaseline(path, canonical, "linux");
  assert.ok(alternate);
  assert.equal(await platformBaseline(path, Buffer.from("changed"), "linux"), undefined);
});
