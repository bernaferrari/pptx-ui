import assert from "node:assert/strict";
import { mkdtemp, readFile, readdir, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { createElement } from "react";
import JSZip from "jszip";
import { Deck, Slide, Text, renderToPptx } from "@pptx-ui/export";
import { toDeckSpec } from "@pptx-ui/core";
import * as react from "pptx-ui";
import { renderPresentation } from "pptx-ui/node";
import { GET } from "../packages/export/examples/weekly-report.mjs";

test("React, plain functions, saved DeckSpec and file export produce the same editable slide", async (t) => {
  const cwd = await mkdtemp(join(tmpdir(), "pptx-ui-bytes-"));
  t.after(() => rm(cwd, { recursive: true, force: true }));
  const title = { id: "headline", role: "title" };
  const label = "Library visits";
  const deck = Deck({ id: "weekly", children: Slide({ id: "counts", children: Text({ ...title, children: label }) }) });
  const element = createElement(
    react.Deck,
    { id: "weekly" },
    createElement(react.Slide, { id: "counts" }, createElement(react.Text, title, label)),
  );
  const document = toDeckSpec(deck);
  const options = { cwd, embeddedSource: { document, target: "wide", targetComposerVersion: 1 } };
  const results = await Promise.all([
    renderToPptx(deck, options),
    renderToPptx(document, options),
    renderToPptx(element, options),
  ]);
  assert.deepEqual(await readdir(cwd), []);
  const outputPath = join(cwd, "library.pptx");
  const file = await renderPresentation(deck, { ...options, outputPath });
  const expected = await readFile(outputPath);
  for (const result of results) {
    assert.deepEqual(Buffer.from(result.bytes), expected);
    assert.deepEqual(result.diagnostics, file.compile.diagnostics);
    assert.deepEqual(result.convertedAssets, []);
    assert.equal(result.embeddedSource.revision, document.provenance.revision);
  }
});

test("weekly report responds to a new selection with a native table and a named attachment", async () => {
  for (const [week, total] of [
    ["2026-W46", 500],
    ["2026-W47", 610],
  ]) {
    const response = await GET(new Request(`https://example.test/reports/weekly?week=${week}`));
    assert.equal(response.status, 200);
    assert.equal(
      response.headers.get("content-type"),
      "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    );
    assert.equal(response.headers.get("content-disposition"), `attachment; filename="library-${week}.pptx"`);
    const zip = await JSZip.loadAsync(await response.arrayBuffer());
    const slide = await zip.file("ppt/slides/slide1.xml").async("string");
    assert.match(slide, /<a:tbl>/u);
    assert.ok(slide.includes(`${total} visits across 2 branches`));
  }
  for (const query of ["", "?week=unknown", "?week=constructor"]) {
    assert.equal((await GET(new Request(`https://example.test/reports/weekly${query}`))).status, 404);
  }
});

test("downloads reject text overflow by default and expose diagnostics in non-strict mode", async () => {
  const deck = Deck({
    id: "bad",
    children: Slide({
      id: "small",
      children: Text({
        id: "headline",
        style: { height: 8, width: 200, fontSize: 20, overflow: "clip" },
        children: "First line\nSecond line",
      }),
    }),
  });
  const options = { layout: "static", text: "heuristic" };
  await assert.rejects(renderToPptx(deck, options), /text\/overflow/u);
  const { diagnostics } = await renderToPptx(deck, { ...options, strict: false });
  assert.ok(diagnostics.some((item) => item.code === "text/overflow"));
});
