import assert from "node:assert/strict";
import test from "node:test";
import { spawnSync } from "node:child_process";
import { mkdtemp, writeFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Canvas } from "skia-canvas";
import { expectedGalleryPages, renderedPdf } from "./helpers/viewer-probes.ts";

test("gallery page counts follow the viewer's visible pages, including portable reveals", () => {
  const slide = { background: "FFFFFF", nodes: [] };
  const slides = [
    { ...slide, id: "cover" },
    { ...slide, id: "market", revealSteps: 2 },
    { ...slide, id: "appendix", hidden: true as const, revealSteps: 3 },
  ];
  assert.equal(expectedGalleryPages({ slides, compatibility: "native" }), 2);
  for (const compatibility of ["portable", "powerpoint-safe", "google-slides-safe"] as const) {
    assert.equal(expectedGalleryPages({ slides, compatibility }), 4);
  }
});

test("gallery probes reject a truncated PDF even if the viewer reported the expected number of slides", async (t) => {
  if (spawnSync("pdfinfo", ["-v"]).status !== 0) return t.skip("pdfinfo is not installed");
  const work = await mkdtemp(join(tmpdir(), "pptx-ui-page-count-"));
  t.after(() => rm(work, { recursive: true, force: true }));
  const source = join(work, "source.pptx");
  const pdf = join(work, "pages.pdf");
  const canvas = new Canvas(320, 180);
  canvas.getContext("2d").fillText("A", 32, 32);
  canvas.newPage().fillText("B", 32, 32);
  await writeFile(pdf, await canvas.toBuffer("pdf"));
  await writeFile(source, "source bytes for hashing");
  const record = await renderedPdf("test", source, pdf, {}, 3, 2);
  assert.equal(record.status, "verified");
  assert.equal(record.slideCount, 2);
  const mismatch = await renderedPdf("test", source, pdf, {}, 3, 3);
  assert.equal(mismatch.status, "error");
  assert.match(mismatch.detail, /Expected 3 page.+observed 2/u);
});
