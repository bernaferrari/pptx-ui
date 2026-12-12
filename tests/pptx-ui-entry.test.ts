import test from "node:test";
import assert from "node:assert/strict";
import { Canvas } from "skia-canvas";
import * as nodeBuild from "pptx-ui";
import { CanvasTextMeasurer, SkiaTextMeasurer } from "pptx-ui/text";

import * as browserBuild from "../packages/pptx-ui/dist/browser.js";
import { Deck, Slide, Text } from "pptx-ui/export";

// Both conditions share a single declaration entry. Check assignability in both directions.
const browserEntry: typeof nodeBuild = browserBuild;
const nodeEntry: typeof browserBuild = nodeBuild;

for (const [target, api] of [
  ["browser", browserEntry],
  ["node", nodeEntry],
] as const) {
  test(`${target} render honors literal and runtime output formats`, async () => {
    const deck = Deck({ children: Slide({ children: Text({ role: "title", children: "Format check" }) }) });
    const options = { text: "heuristic", layout: "static" } as const;
    const html: string = await api.render(deck, { ...options, html: true });
    const pptx: Uint8Array<ArrayBuffer> = await api.render(deck, { ...options, html: false });
    assert.match(html, /Format check/u);
    assert.deepEqual([...pptx.subarray(0, 2)], [80, 75]);
    for (const format of [true, false]) {
      const choice = { ...options, html: format };
      const output = await api.render(deck, choice);
      // @ts-expect-error A boolean switch cannot guarantee PowerPoint bytes.
      const bytes: Uint8Array = output;
      assert.equal(typeof bytes === "string", format);
    }
  });
}

test("the browser and Node builds of pptx-ui export the same names", () => {
  assert.deepEqual(Object.keys(browserBuild).sort(), Object.keys(nodeBuild).sort());
  for (const name of [
    "render",
    "toPptx",
    "toHtml",
    "toPptxResponse",
    "compilePresentation",
    "renderHtmlDocument",
    "Tailwind",
    "Deck",
    "Slide",
    "Table",
    "Card",
  ]) {
    assert.equal(typeof (nodeBuild as Record<string, unknown>)[name], "function", name);
  }
  assert.equal(nodeBuild.PPTX_MEDIA_TYPE, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
});

test("toPptx, toHtml, render, and toPptxResponse work from the single pptx-ui entry", async () => {
  const { Deck, Slide, Tailwind, Text, PPTX_MEDIA_TYPE, render, toHtml, toPptx, toPptxResponse } = nodeBuild;
  const deck = Deck({ children: Slide({ children: Text({ role: "title", children: "Hello" }) }) }) as never;

  const bytes = await toPptx(deck);
  assert.ok(bytes instanceof Uint8Array);
  assert.deepEqual([...bytes.subarray(0, 2)], [0x50, 0x4b], "a .pptx is a ZIP archive");

  const renderedBytes = await render(deck);
  assert.ok(renderedBytes instanceof Uint8Array);
  assert.deepEqual([...renderedBytes.subarray(0, 2)], [0x50, 0x4b]);

  const html = await toHtml(deck);
  assert.match(html, /<!doctype html>/iu);
  assert.match(html, /Hello/u);

  const renderedHtml = await render(deck, { html: true });
  assert.equal(renderedHtml, html);

  const response = await toPptxResponse(deck, { filename: "../quarterly review" });
  assert.equal(response.status, 200);
  assert.equal(response.headers.get("content-type"), PPTX_MEDIA_TYPE);
  assert.equal(response.headers.get("content-disposition"), 'attachment; filename="quarterly review.pptx"');
  const responseBytes = new Uint8Array(await response.arrayBuffer());
  assert.deepEqual([...responseBytes.subarray(0, 2)], [0x50, 0x4b]);

  const unicodeResponse = await toPptxResponse(deck, { filename: "Q3 — 季度报告" });
  assert.equal(
    unicodeResponse.headers.get("content-disposition"),
    `attachment; filename="Q3 _ ____.pptx"; filename*=UTF-8''${encodeURIComponent("Q3 — 季度报告.pptx")}`,
  );
  assert.equal(typeof Tailwind, "function");
});

test("the browser text measurer matches Skia when given the same canvas", () => {
  const context = new Canvas(16, 16).getContext("2d");
  const canvas = new CanvasTextMeasurer({ context });
  const skia = new SkiaTextMeasurer();
  const request = {
    text: "Every mix grew better under cover.",
    width: 300,
    style: {
      fontFamily: "Arial",
      fontSize: 24,
      minFontSize: 24,
      fontWeight: 700,
      italic: false,
      letterSpacing: 0,
      lineHeight: 1.2,
      horizontalSafety: 1,
      verticalSafety: 1,
      overflow: "visible",
    },
  } as never;
  const fromCanvas = canvas.measure(request);
  const fromSkia = skia.measure(request);
  assert.deepEqual(fromCanvas.lines, fromSkia.lines);
  assert.ok(
    Math.abs(fromCanvas.width - fromSkia.width) / fromSkia.width < 0.01,
    `${fromCanvas.width} vs ${fromSkia.width}`,
  );
});
