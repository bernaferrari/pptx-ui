// Regression coverage for render-html fixes:
// 1. Connector colors resolve TokenRef against the deck theme and accept
//    "#RRGGBB" strings without emitting an invalid "##RRGGBB" SVG paint
//    (mirrors render-pptx's resolution).
// 2. Scatter charts with explicit xs place dots AND axis ticks on the same
//    value-proportional scale instead of mixing even index spacing with
//    value scaling. Run: node --test tests/html-renderer-color-scatter.test.mjs
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import assert from "node:assert/strict";
import { compile, token } from "@pptx-ui/core";
import { Box, Chart, Connector, Deck, Slide } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { renderHtml } from "pptx-ui/render-html";
import { HeuristicTextMeasurer } from "pptx-ui/text";

const deck = Deck({
  id: "html-fix-deck",
  layout: { width: 960, height: 540 },
  children: [
    Slide({
      style: { padding: 0 },
      children: [
        Box({ id: "hex-a", style: { position: "absolute", left: 40, top: 40, width: 80, height: 50 } }),
        Box({ id: "hex-b", style: { position: "absolute", left: 240, top: 200, width: 80, height: 50 } }),
        Box({ id: "token-a", style: { position: "absolute", left: 520, top: 40, width: 80, height: 50 } }),
        Box({ id: "token-b", style: { position: "absolute", left: 720, top: 200, width: 80, height: 50 } }),
        Connector({
          id: "conn-hex",
          from: { node: "hex-a" },
          to: { node: "hex-b" },
          color: "#FF0000",
          endArrow: "triangle",
        }),
        Connector({
          id: "conn-token",
          from: { node: "token-a" },
          to: { node: "token-b" },
          color: token("colors.destructive"),
        }),
        Chart({
          id: "scatter-xs",
          kind: "scatter",
          categories: ["p1", "p2", "p3"],
          xs: [1, 2, 100],
          series: [{ name: "S", values: [4, 4, 4] }],
          style: { position: "absolute", left: 60, top: 280, width: 840, height: 220 },
        }),
      ],
    }),
  ],
});

const dir = await mkdtemp(join(tmpdir(), "html-renderer-fixes-"));
const compiled = compile(deck, { layoutEngine: new StaticLayoutEngine(), textMeasurer: new HeuristicTextMeasurer() });
const htmlPath = join(dir, "fixes.html");
await renderHtml(compiled.deck, { outputPath: htmlPath, diagnostics: compiled.diagnostics });
const html = await readFile(htmlPath, "utf8");

// Bug A: connector paint must be a bare hex (no "#" prefix doubling) and match
// what render-pptx resolves for the same ColorValues.
const hexStroke = html.match(/data-node-id="conn-hex"[^>]*>.*?<path d="[^"]*"[^>]*stroke="#([^"]+)"/su)?.[1];
assert.equal(hexStroke, "FF0000", `hex connector resolves to FF0000, got ${hexStroke}`);
const tokenStroke = html.match(/data-node-id="conn-token"[^>]*>.*?<path d="[^"]*"[^>]*stroke="#([^"]+)"/su)?.[1];
assert.equal(tokenStroke, "B73A4A", `themed connector resolves destructive token, got ${tokenStroke}`);
assert.ok(!html.includes('stroke="##'), "no doubled # in any stroke");
assert.ok(!html.includes('fill="##'), "no doubled # in any fill");

// Bug B: scatter dots sit at value-proportional x positions.
const dots = [...html.matchAll(/<circle class="chart-scatter-dot"[^>]*data-x="([-\d.]+)"[^>]*cx="([-\d.]+)"/gu)].map(
  (match) => ({ xValue: Number(match[1]), cx: Number(match[2]) }),
);
assert.deepEqual(
  dots.map((dot) => dot.xValue),
  [1, 2, 100],
  "all three xs rendered as dots",
);
const [first, middle, last] = dots;
const span = last.cx - first.cx;
assert.ok(span > 0, "dot span positive");
for (const dot of dots) {
  const expected = first.cx + ((dot.xValue - 1) / 99) * span;
  assert.ok(
    Math.abs(dot.cx - expected) < 0.01,
    `dot x=${dot.xValue} proportional (${dot.cx} vs ${expected.toFixed(2)})`,
  );
}
assert.ok(Math.abs(middle.cx - (first.cx + span / 99)) < 0.01);

// Ticks share the dot scale: 5 evenly-spaced VALUE ticks across [min(xs), max(xs)].
const ticks = [...html.matchAll(/<text class="chart-scatter-tick" data-value="([-\d.]+)" x="([-\d.]+)"/gu)].map(
  (match) => ({ value: Number(match[1]), x: Number(match[2]) }),
);
assert.equal(ticks.length, 5, "five numeric ticks emitted");
assert.equal(ticks[0].value, 1);
assert.equal(ticks[4].value, 100);
const tickSpan = ticks[4].x - ticks[0].x;
assert.ok(tickSpan > 0, "tick span positive");
for (const tick of ticks) {
  const expected = ticks[0].x + ((tick.value - 1) / 99) * tickSpan;
  assert.ok(
    Math.abs(tick.x - expected) < 0.01,
    `tick value=${tick.value} proportional (${tick.x} vs ${expected.toFixed(2)})`,
  );
}
// Tick and dot scales coincide at the domain extremes (same mapping).
assert.ok(Math.abs(ticks[4].x - last.cx) < 0.01, "tick at max value aligns with dot at same x value");
// Category strings are gone from the xs-mode axis (they would mislead).
const chartSvg = html.slice(html.indexOf('data-chart-kind="scatter"'));
assert.ok(
  !chartSvg.includes(">p1<") && !chartSvg.includes(">p3<"),
  "category strings absent from xs-mode scatter axis",
);

await rm(dir, { recursive: true, force: true });
console.log("HTML RENDERER FIXES PASS");
