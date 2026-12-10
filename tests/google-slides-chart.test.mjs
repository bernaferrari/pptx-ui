import test from "node:test";
import assert from "node:assert/strict";
import { compile } from "@pptx-ui/core";
import { Chart, Deck, Slide } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";

function chartDeck(compatibility) {
  return Deck({
    id: "chart-deck",
    compatibility,
    children: Slide({
      id: "chart-slide",
      title: "Revenue",
      children: Chart({
        id: "revenue-chart",
        kind: "bar",
        title: "Revenue by region",
        categories: ["North", "South"],
        series: [{ name: "2026", values: [3, 4] }],
        style: { width: 400, height: 240 },
      }),
    }),
  });
}

const lint = (compatibility) =>
  compile(chartDeck(compatibility), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  }).diagnostics.filter((item) => item.code === "chart/image-in-google-slides");

test("profiles that target Google Slides report each chart it imports as a picture", () => {
  for (const profile of ["google-slides-safe", "portable"]) {
    const found = lint(profile);
    assert.equal(found.length, 1, profile);
    assert.equal(found[0].severity, "info");
    assert.equal(found[0].nodeId, "revenue-chart");
    assert.match(found[0].suggestion, /native Table/u);
  }
});

test("PowerPoint-only profiles do not report the Google Slides chart conversion", () => {
  for (const profile of ["native", "powerpoint-safe"]) assert.deepEqual(lint(profile), [], profile);
});
