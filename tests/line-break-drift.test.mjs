import test from "node:test";
import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { promisify } from "node:util";
import { Canvas } from "skia-canvas";
import { compile, createLayoutSnapshot, measureLineBreakDrift, parsePdfTextLayout } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { SkiaTextMeasurer } from "pptx-ui/text";

const run = promisify(execFile);

function snapshot() {
  const deck = Deck({
    id: "drift-deck",
    layout: { width: 480, height: 270 },
    theme: { slide: { padding: 20 } },
    children: Slide({
      id: "drift-slide",
      title: "Drift",
      children: [
        Text({
          id: "drift-title",
          style: { width: 220, fontSize: 18, fontFamily: "Liberation Sans" },
          children: "Every mix grew better under cover this season",
        }),
        Text({
          id: "drift-note",
          style: { position: "absolute", left: 20, bottom: 8, width: 400, fontSize: 12, fontFamily: "Liberation Sans" },
          children: "A short note",
        }),
      ],
    }),
  });
  const result = compile(deck, { layoutEngine: new StaticLayoutEngine(), textMeasurer: new SkiaTextMeasurer() });
  return createLayoutSnapshot(result.deck);
}

/** Simulate a viewer: one word element per word, in PDF points, top-left origin. */
function pageFor(snap, linesFor) {
  const words = [];
  const visit = (nodes) => {
    for (const node of nodes) {
      if (node.text) {
        const lines = linesFor(node);
        const lineHeight = node.text.fontSize * 1.2;
        lines.forEach((line, index) => {
          let x = node.frame.x;
          const y = node.frame.y + index * lineHeight;
          for (const word of line.split(" ")) {
            const width = word.length * node.text.fontSize * 0.5;
            words.push({ text: word, xMin: x, xMax: x + width, yMin: y, yMax: y + node.text.fontSize });
            x += width + node.text.fontSize * 0.25;
          }
        });
      }
      visit(node.children);
    }
  };
  visit(snap.slides[0].nodes);
  return { width: snap.size.width, height: snap.size.height, words };
}

test("pdftotext bbox XHTML parses into pages and decoded words", () => {
  const pages = parsePdfTextLayout(`<!DOCTYPE html><html><body><doc>
<page width="960.000000" height="540.000000"><flow><block><line>
<word xMin="10" yMin="20" xMax="40" yMax="34">R&amp;D</word><word xMin="44" yMin="20" xMax="60" yMax="34">&#x2014;</word>
</line></block></flow></page>
<page width="960" height="540"></page>
</doc></body></html>`);
  assert.equal(pages.length, 2);
  assert.deepEqual(
    pages[0].words.map((word) => word.text),
    ["R&D", "—"],
  );
  assert.equal(pages[1].words.length, 0);
});

test("identical breaks report zero drift", () => {
  const snap = snapshot();
  const report = measureLineBreakDrift(snap, [pageFor(snap, (node) => node.text.lines)], { viewer: "fake" });
  assert.equal(report.format, "pptx-ui-line-break-drift/v1");
  assert.equal(report.summary.textNodes, 2);
  assert.equal(report.summary.exact, 2);
  assert.equal(report.summary.driftRate, 0);
});

test("a viewer that breaks differently is reported with its line-count delta", () => {
  const snap = snapshot();
  const title = snap.slides[0].nodes.find((node) => node.id === "drift-title");
  const words = title.text.value.split(" ");
  assert.ok(title.text.lines.length < words.length, "fixture title should wrap into fewer lines than words");
  const report = measureLineBreakDrift(snap, [
    pageFor(snap, (node) => (node.id === "drift-title" ? words : node.text.lines)),
  ]);
  const result = report.nodes.find((node) => node.nodeId === "drift-title");
  assert.equal(result.status, "different-line-count");
  assert.equal(result.lineCountDelta, words.length - title.text.lines.length);
  assert.equal(report.summary.exact, 1);
  assert.equal(report.summary.driftRate, 0.5);
  assert.equal(report.summary.maxLineCountDelta, words.length - title.text.lines.length);
});

test("text missing from the PDF is reported as not found, not as drift", () => {
  const snap = snapshot();
  const report = measureLineBreakDrift(snap, [
    pageFor(snap, (node) => (node.id === "drift-note" ? [] : node.text.lines)),
  ]);
  assert.equal(report.summary.notFound, 1);
  assert.equal(report.summary.compared, 1);
  assert.equal(report.summary.driftRate, 0);
});

test("a real PDF read through pdftotext round-trips the laid-out breaks", async (t) => {
  try {
    await run("pdftotext", ["-v"]);
  } catch {
    return t.skip("pdftotext is not installed");
  }
  const snap = snapshot();
  const canvas = new Canvas(snap.size.width, snap.size.height);
  const ctx = canvas.getContext("2d");
  ctx.textBaseline = "top";
  const draw = (nodes) => {
    for (const node of nodes) {
      if (node.text) {
        ctx.font = `${node.text.fontSize}px "Liberation Sans", Arial`;
        node.text.lines.forEach((line, index) => {
          ctx.fillText(line, node.frame.x, node.frame.y + index * node.text.fontSize * 1.2);
        });
      }
      draw(node.children);
    }
  };
  draw(snap.slides[0].nodes);
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-drift-"));
  try {
    const pdfPath = join(directory, "viewer.pdf");
    await writeFile(pdfPath, await canvas.toBuffer("pdf"));
    const { stdout } = await run("pdftotext", ["-bbox-layout", pdfPath, "-"]);
    const report = measureLineBreakDrift(snap, parsePdfTextLayout(stdout), { viewer: "skia-pdf" });
    assert.equal(report.summary.compared, 2);
    assert.equal(report.summary.exact, 2, JSON.stringify(report.nodes, null, 2));
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});
