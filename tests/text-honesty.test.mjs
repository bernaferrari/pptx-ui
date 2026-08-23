import test from "node:test";
import assert from "node:assert/strict";
import { compile } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/jsx";
import { StaticLayoutEngine } from "@pptx-ui/layout";
import { HeuristicTextMeasurer } from "@pptx-ui/text";

const baseStyle = {
  fontFamily: "Arial",
  fontSize: 20,
  minFontSize: 8,
  fontWeight: 400,
  italic: false,
  lineHeight: 1.2,
  letterSpacing: 0,
  horizontalSafety: 1,
  verticalSafety: 1,
};

test("geometric overflow: a box shorter than one line reports overflow under overflow:error", () => {
  const measurer = new HeuristicTextMeasurer();
  const result = measurer.measure({
    text: "Title",
    width: 200,
    height: 8,
    maxLines: 1,
    style: { ...baseStyle, overflow: "error" },
  });
  assert.equal(result.overflowed, true);
});

test("geometric overflow: width <= 0 with non-empty text reports overflow", () => {
  const measurer = new HeuristicTextMeasurer();
  const result = measurer.measure({
    text: "Hi",
    width: 0,
    height: 24,
    style: { ...baseStyle, overflow: "error" },
  });
  assert.equal(result.overflowed, true);
});

test("truncate still sets truncated and does not treat ellipsis as overflow:error", () => {
  const measurer = new HeuristicTextMeasurer();
  const result = measurer.measure({
    text: "A deliberately long sentence for a single line",
    width: 90,
    height: 24,
    maxLines: 1,
    style: { ...baseStyle, overflow: "truncate" },
  });
  assert.equal(result.truncated, true);
  assert.equal(result.overflowed, false);
  assert.match(result.lines[0], /…$/u);
});

test("truncate cannot claim success when the box is shorter than one full line", () => {
  const measurer = new HeuristicTextMeasurer();
  const result = measurer.measure({
    text: "First\nSecond",
    width: 200,
    height: 23,
    style: { ...baseStyle, overflow: "truncate" },
  });

  assert.deepEqual(result.lines, ["First"]);
  assert.equal(result.height, 24);
  assert.equal(result.truncated, true);
  assert.equal(result.overflowed, true);
});

test("clip cannot claim success when the box is shorter than one full line", () => {
  const measurer = new HeuristicTextMeasurer();
  const result = measurer.measure({
    text: "First\nSecond",
    width: 200,
    height: 23,
    style: { ...baseStyle, overflow: "clip" },
  });

  assert.deepEqual(result.lines, ["First"]);
  assert.equal(result.height, 24);
  assert.equal(result.truncated, false);
  assert.equal(result.overflowed, true);
});

test("strict compilation rejects impossible-height truncate and clip text", () => {
  for (const overflow of ["truncate", "clip"]) {
    const source = Deck({
      id: `${overflow}-height-deck`,
      layout: { width: 320, height: 180 },
      theme: { slide: { padding: 0 } },
      children: Slide({
        id: `${overflow}-height-slide`,
        style: { padding: 0 },
        children: Text({
          id: `${overflow}-height-text`,
          style: {
            width: 200,
            height: 8,
            fontFamily: "Arial",
            fontSize: 20,
            lineHeight: 1.2,
            overflow,
          },
          children: "First line\nSecond line",
        }),
      }),
    });
    const options = {
      layoutEngine: new StaticLayoutEngine(),
      textMeasurer: new HeuristicTextMeasurer(),
    };
    const result = compile(source, options);

    assert.ok(result.diagnostics.some((item) => item.code === "text/overflow"));
    assert.throws(
      () => compile(source, { ...options, strict: true }),
      /text\/overflow/u,
    );
  }
});

test("substituted and missing fonts emit diagnostics naming the requested family", () => {
  const measurer = new HeuristicTextMeasurer();
  const substituted = compile(
    Deck({
      id: "font-deck",
      layout: { width: 320, height: 180 },
      theme: { slide: { padding: 0 } },
      children: Slide({
        id: "font-slide",
        style: { padding: 0 },
        children: Text({
          id: "arial-title",
          style: { width: 280, height: 40, fontFamily: "Arial", fontSize: 16, overflow: "clip" },
          children: "Arial text",
        }),
      }),
    }),
    { layoutEngine: new StaticLayoutEngine(), textMeasurer: measurer },
  );
  const arial = substituted.diagnostics.filter((item) => item.code === "font/substituted");
  assert.ok(arial.length > 0);
  assert.match(arial[0]?.message ?? "", /Arial/u);

  const missing = compile(
    Deck({
      id: "missing-font-deck",
      layout: { width: 320, height: 180 },
      theme: { slide: { padding: 0 } },
      children: Slide({
        id: "missing-font-slide",
        style: { padding: 0 },
        children: Text({
          id: "missing-title",
          style: { width: 280, height: 40, fontFamily: "DefinitelyMissingFont123", fontSize: 16, overflow: "clip" },
          children: "Missing font text",
        }),
      }),
    }),
    { layoutEngine: new StaticLayoutEngine(), textMeasurer: measurer },
  );
  const missingDiag = missing.diagnostics.filter((item) => item.code === "font/missing");
  assert.ok(missingDiag.length > 0);
  assert.match(missingDiag[0]?.message ?? "", /DefinitelyMissingFont123/u);
});
