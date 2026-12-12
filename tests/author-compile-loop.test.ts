import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { compile } from "@pptx-ui/core";
import { studioStarterDeckSpec } from "pptx-ui/studio-protocol";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { renderPresentation } from "pptx-ui/node";
import { HeuristicTextMeasurer } from "pptx-ui/text";

test("renderPresentation writes native PPTX and a real HTML preview for the Studio starter", async (t) => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-author-loop-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const result = await renderPresentation(studioStarterDeckSpec, {
    outputPath: join(directory, "board-update.pptx"),
    layout: "static",
    text: "heuristic",
    strict: false,
  });

  const pptx = await readFile(result.outputPath);
  assert.deepEqual([...pptx.subarray(0, 2)], [0x50, 0x4b]);

  assert.ok(result.previewPath);
  const html = await readFile(result.previewPath, "utf8");
  const start = html.trimStart().toLowerCase();
  assert.ok(
    start.startsWith("<!doctype html") || start.startsWith("<html"),
    `HTML preview must be a document, got: ${html.slice(0, 80)}`,
  );
  assert.match(html, /data-node-id="studio-metrics--header--title"/u);
  assert.match(html, /A responsive source with native PowerPoint output/u);
});

test("compile diagnostics that name a node include its explicit id", () => {
  const result = compile(
    Deck({
      id: "overflow-deck",
      layout: { width: 320, height: 180 },
      theme: { slide: { padding: 0 } },
      children: Slide({
        id: "overflow-slide",
        style: { padding: 0 },
        children: Text({
          id: "overflow-title",
          role: "title",
          style: { width: 40, height: 12, fontSize: 28, minFontSize: 28, overflow: "error" },
          children: "This headline cannot fit the box",
        }),
      }),
    }),
    { layoutEngine: new StaticLayoutEngine(), textMeasurer: new HeuristicTextMeasurer(), lint: true },
  );
  const overflow = result.diagnostics.filter((item) => item.code === "text/overflow");
  assert.ok(overflow.length > 0, JSON.stringify(result.diagnostics));
  assert.equal(overflow[0]?.nodeId, "overflow-title");
  assert.match(overflow[0]?.message ?? "", /pt/u);
});
