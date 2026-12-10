import test from "node:test";
import assert from "node:assert/strict";
import { compile } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer, SkiaTextMeasurer, wrapText } from "pptx-ui/text";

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

test("Skia honors custom aliases and keeps horizontal safety in its width cache key", () => {
  const measurer = new SkiaTextMeasurer({ fontAliases: { BrandSans: "Liberation Serif" } });
  const base = measurer.measure({
    text: "Cache-sensitive text",
    style: { ...baseStyle, fontFamily: "BrandSans", horizontalSafety: 1 },
  });
  const wider = measurer.measure({
    text: "Cache-sensitive text",
    style: { ...baseStyle, fontFamily: "BrandSans", horizontalSafety: 2 },
  });
  assert.equal(base.fontFamilyUsed, "Liberation Serif");
  assert.equal(base.fontMissing, false);
  assert.ok(
    wider.width > base.width * 1.9,
    `expected safety multiplier to affect cached width (${base.width} -> ${wider.width})`,
  );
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
    assert.throws(() => compile(source, { ...options, strict: true }), /text\/overflow/u);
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
          id: "helvetica-title",
          style: { width: 280, height: 40, fontFamily: "Helvetica", fontSize: 16, overflow: "clip" },
          children: "Helvetica text",
        }),
      }),
    }),
    { layoutEngine: new StaticLayoutEngine(), textMeasurer: measurer },
  );
  const helvetica = substituted.diagnostics.filter((item) => item.code === "font/substituted");
  assert.ok(helvetica.length > 0);
  assert.match(helvetica[0]?.message ?? "", /Helvetica/u);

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

test("nonbreaking spaces keep quantities together when the next line has room", () => {
  const wrap = (text) => wrapText(text, 12, baseStyle, (line) => line.length);
  assert.deepEqual(wrap("Doors at 10 am"), ["Doors at 10", "am"]);
  for (const space of ["\u00a0", "\u202f"]) {
    assert.deepEqual(wrap(`Doors at 10${space}am`), ["Doors at", `10${space}am`]);
  }
});

test("an intrinsic text width rounded down by Yoga still fits the same word", () => {
  const measure = (value) => value.length * 9.4392;
  const width = Math.fround(measure("Rest"));
  assert.deepEqual(wrapText("Rest", width, baseStyle, measure), ["Rest"]);
  assert.deepEqual(wrapText("Rest", width - 0.01, baseStyle, measure), ["Res", "t"]);
});

test("custom text roles inherit scoped body typography and accept local overrides", () => {
  const source = Deck({
    id: "press",
    theme: {
      typography: {
        body: { fontWeight: 500 },
        quote: { italic: true, fontSize: 26 },
      },
    },
    children: Slide({
      id: "proof",
      theme: {
        typography: {
          body: { fontFamily: "Liberation Serif", lineHeight: 1.5, minFontSize: 18, textTransform: "uppercase" },
        },
      },
      children: [
        Text({ id: "quote", role: "quote", children: "Readable" }),
        Text({
          id: "aside",
          role: "quote",
          style: { italic: false, fontSize: 21, textTransform: "none" },
          children: "Local",
        }),
        Text({ id: "title", role: "title", children: "Proof" }),
      ],
    }),
  });
  const compiled = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  const [quote, aside, title] = compiled.deck.slides[0].nodes.map((node) => node.text);
  assert.equal(quote.fontFamily, "Liberation Serif");
  assert.equal(quote.fontWeight, 500);
  assert.equal(quote.lineHeight, 1.5);
  assert.equal(quote.italic, true);
  assert.equal(quote.fontSize, 26);
  assert.equal(quote.text, "READABLE");
  assert.equal(aside.fontSize, 21);
  assert.equal(aside.italic, false);
  assert.equal(aside.text, "Local");
  assert.equal(title.fontWeight, 700);
  assert.equal(title.text, "Proof");
});

test("Skia measures an installed family directly and gives an explicit alias precedence", async () => {
  const { createRequire } = await import("node:module");
  const { Canvas, FontLibrary } = createRequire(import.meta.resolve("pptx-ui/text"))("skia-canvas");
  const family = FontLibrary.families.find((name) => !name.startsWith("Liberation ")) ?? FontLibrary.families[0];
  assert.ok(family, "Skia needs at least one installed family for native text measurement");
  const sample = "Proof 104";
  const request = { text: sample, style: { ...baseStyle, fontFamily: family } };
  const result = new SkiaTextMeasurer().measure(request);
  assert.equal(result.fontFamilyUsed, family);
  assert.equal(result.fontMissing, false);
  assert.equal(result.fontSubstituted, false);
  const ctx = new Canvas(16, 16).getContext("2d");
  ctx.font = `normal 400 ${20 * (96 / 72)}px "${family}"`;
  assert.ok(Math.abs(result.width - ctx.measureText(sample).width / (96 / 72)) < 0.01);
  const fallback = family === "Liberation Serif" ? "Liberation Sans" : "Liberation Serif";
  const mapped = new SkiaTextMeasurer({ fontAliases: { [family]: fallback } }).measure(request);
  assert.equal(mapped.fontFamilyUsed, fallback);
  assert.equal(mapped.fontSubstituted, true);
});

test("balanced paragraphs keep the greedy line count, explicit breaks and nonbreaking phrases", () => {
  const measure = (text) => text.length;
  const wrap = (text, width, mode) => wrapText(text, width, baseStyle, measure, mode);
  const sentence = "Plan for 10\u00a0am today again";
  assert.deepEqual(wrap(sentence, 22, "wrap"), ["Plan for 10\u00a0am today", "again"]);
  assert.deepEqual(wrap(sentence + "\r\n\nAfter lunch", 22, "balance"), [
    "Plan for 10\u00a0am",
    "today again",
    "",
    "After lunch",
  ]);
  for (const width of [0, 1, 8, 12, 30, Infinity]) {
    const text = "A verylongword at 10\u202fam";
    assert.equal(wrap(text, width, "balance").length, wrap(text, width).length);
  }
  const source = Deck({
    children: Slide({ children: Text({ id: "unknown-wrap", style: { textWrap: "pretty" }, children: "Unknown" }) }),
  });
  assert.throws(
    () => compile(source, { layoutEngine: new StaticLayoutEngine(), textMeasurer: new HeuristicTextMeasurer() }),
    /unknown-wrap.*textWrap|textWrap.*unknown-wrap/u,
  );
});
