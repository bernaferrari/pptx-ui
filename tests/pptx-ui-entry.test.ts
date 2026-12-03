import test from "node:test";
import assert from "node:assert/strict";
import { Canvas } from "skia-canvas";
import * as nodeBuild from "pptx-ui";
import { CanvasTextMeasurer, SkiaTextMeasurer } from "@pptx-ui/text";

const browserBuild = await import(new URL("../packages/pptx-ui/dist/browser.js", import.meta.url).href);

test("the browser and Node builds of pptx-ui export the same names", () => {
  assert.deepEqual(Object.keys(browserBuild).sort(), Object.keys(nodeBuild).sort());
  for (const name of ["toPptx", "compilePresentation", "renderHtmlDocument", "Deck", "Slide", "Table", "Card"]) {
    assert.equal(typeof (nodeBuild as Record<string, unknown>)[name], "function", name);
  }
});

test("toPptx returns the bytes of a PowerPoint file", async () => {
  const { Deck, Slide, Text, toPptx } = nodeBuild;
  const bytes = await toPptx(
    Deck({ children: Slide({ children: Text({ role: "title", children: "Hello" }) }) }) as never,
  );
  assert.ok(bytes instanceof Uint8Array);
  assert.deepEqual([...bytes.subarray(0, 2)], [0x50, 0x4b], "a .pptx is a ZIP archive");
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
