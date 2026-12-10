import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Chart, Deck, Slide, Table } from "@pptx-ui/core/jsx";
import { renderPresentation } from "pptx-ui/node";
import { renderHtml } from "pptx-ui/render-html";

function dataDeck() {
  return Deck({
    id: "native-objects",
    title: "Table and chart",
    layout: { width: 960, height: 540 },
    children: Slide({
      id: "data-slide",
      style: { padding: 24, gap: 16 },
      children: [
        Table({
          id: "q2-metrics-table",
          header: true,
          fontSize: 12,
          headerFill: "1A2B3E",
          headerColor: "D1DDE7",
          borderColor: "294157",
          borderWidth: 0.75,
          columns: [
            { header: "Metric", width: 220 },
            { header: "Value", width: 140, align: "right" },
          ],
          rows: [
            ["Growth", { text: "42%", align: "right", bold: true }],
            ["Reliability", { text: "99.98%", align: "right", color: "176B68" }],
          ],
          style: { width: 420, height: 180 },
        }),
        Chart({
          id: "q2-growth-chart",
          kind: "bar",
          title: "Quarterly growth",
          showLegend: true,
          legendPos: "b",
          categories: ["Q1", "Q2", "Q3"],
          series: [
            { name: "Revenue", values: [12, 18, 24], color: "176B68" },
            { name: "Reliability", values: [91, 96, 99], color: "6657D9" },
          ],
          style: { width: 420, height: 220 },
        }),
      ],
    }),
  });
}

function extractPptx(pptxPath, dest) {
  execFileSync("unzip", ["-o", "-qq", pptxPath, "-d", dest]);
}

async function readExtracted(dest, entry) {
  return readFile(join(dest, entry), "utf8");
}

function objectNames(slideXml) {
  return [...slideXml.matchAll(/name="([^"]+)"/gu)].map((match) => match[1]);
}

test("native table and chart are written as editable OOXML objects with semantic names", async (t) => {
  const source = dataDeck();
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-native-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const outputPath = join(dir, "table-chart.pptx");
  const result = await renderPresentation(source, {
    outputPath,
    layout: "static",
    text: "heuristic",
    lint: false,
    writeManifest: true,
  });

  assert.equal(result.compile.stats.slideCount, 1);
  const listing = execFileSync("unzip", ["-l", outputPath], { encoding: "utf8" });
  assert.match(listing, /ppt\/slides\/slide1\.xml/u);
  assert.match(listing, /ppt\/charts\/chart/u);

  const extracted = join(dir, "extracted");
  extractPptx(outputPath, extracted);
  const slideXml = await readExtracted(extracted, "ppt/slides/slide1.xml");
  assert.match(slideXml, /<a:tbl[\s>]/u);
  assert.match(slideXml, /q2-metrics-table/u);
  assert.match(slideXml, /q2-growth-chart/u);
  assert.match(slideXml, /Growth/u);
  assert.match(slideXml, /42%/u);
  assert.match(slideXml, /Reliability/u);
  assert.match(slideXml, /99\.98%/u);
  assert.doesNotMatch(slideXml, /q2-metrics-table\.png/u);
});

test("structural PPTX golden: content types, relationships, series and cell text", async (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: Date.UTC(2026, 0, 1) });
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-golden-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const firstPath = join(dir, "golden.pptx");
  const secondPath = join(dir, "golden-2.pptx");
  const first = await renderPresentation(dataDeck(), {
    outputPath: firstPath,
    layout: "static",
    text: "heuristic",
    lint: false,
  });
  t.mock.timers.setTime(Date.UTC(2026, 0, 2));
  await renderPresentation(dataDeck(), {
    outputPath: secondPath,
    layout: "static",
    text: "heuristic",
    lint: false,
  });

  const firstDir = join(dir, "first");
  const secondDir = join(dir, "second");
  assert.ok(
    (await readFile(firstPath)).equals(await readFile(secondPath)),
    "PPTX and embedded workbooks must reproduce byte for byte",
  );
  extractPptx(firstPath, firstDir);
  extractPptx(secondPath, secondDir);

  const entries = execFileSync("unzip", ["-Z1", firstPath], { encoding: "utf8" }).trim().split("\n").sort();
  const expectedEntries = ["[Content_Types].xml", "ppt/slides/slide1.xml"];
  for (const entry of expectedEntries) assert.ok(entries.includes(entry), `missing ${entry}`);
  assert.ok(
    entries.some((entry) => /ppt\/charts\/chart\d+\.xml$/u.test(entry)),
    "missing chart part",
  );

  const types = await readExtracted(firstDir, "[Content_Types].xml");
  assert.match(types, /presentationml\.presentation\.main/u);
  assert.match(types, /drawingml\.chart/u);

  const rels = await readExtracted(firstDir, "ppt/slides/_rels/slide1.xml.rels");
  assert.match(rels, /relationships\/chart/u);

  const slideXml = await readExtracted(firstDir, "ppt/slides/slide1.xml");
  const names = objectNames(slideXml);
  assert.ok(names.includes("q2-metrics-table"));
  assert.ok(names.includes("q2-growth-chart"));

  const chartEntry = entries.find((entry) => /^ppt\/charts\/chart\d+\.xml$/u.test(entry));
  assert.ok(chartEntry);
  const chartXml = await readExtracted(firstDir, chartEntry);
  assert.match(chartXml, /Revenue/u);
  assert.match(chartXml, /Reliability/u);
  assert.match(chartXml, /Q1/u);

  const normalizeEntry = (entry) => entry.replace(/chart\d+/gu, "chartN").replace(/Worksheet\d+/gu, "WorksheetN");
  const firstFingerprint = {
    entries: entries.map(normalizeEntry),
    names: objectNames(slideXml).sort(),
    tableCells: [...slideXml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((match) => match[1]),
  };
  const secondSlide = await readExtracted(secondDir, "ppt/slides/slide1.xml");
  const secondFingerprint = {
    entries: execFileSync("unzip", ["-Z1", secondPath], { encoding: "utf8" })
      .trim()
      .split("\n")
      .map(normalizeEntry)
      .sort(),
    names: objectNames(secondSlide).sort(),
    tableCells: [...secondSlide.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((match) => match[1]),
  };
  assert.deepEqual(secondFingerprint, firstFingerprint);
  assert.ok(firstFingerprint.tableCells.includes("Growth"));
  assert.ok(firstFingerprint.tableCells.includes("42%"));
  assert.equal(first.compile.stats.slideCount, 1);

  const htmlPath = join(dir, "golden.html");
  await renderHtml(first.compile.deck, { outputPath: htmlPath, diagnostics: [] });
  const html = await readFile(htmlPath, "utf8");
  assert.match(html, /data-native="table"/u);
  assert.match(html, /data-native="chart"/u);
  assert.match(html, /data-chart-series="Revenue,Reliability"/u);
  assert.match(html, /data-font-size="12"/u);
});

test("strict builds catch table columns wider than their resolved frame", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "table-column-fit-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const source = (widths) =>
    Deck({
      id: "museum",
      children: Slide({
        id: "waits",
        title: "Museum waits",
        style: { padding: 52 },
        children: Table({
          id: "wait-table",
          columns: widths.map((width) => ({ header: "Wait", width })),
          rows: [["28", "14", "18", "16"]],
          style: { height: 160 },
        }),
      }),
    });
  const options = { outputPath: join(dir, "waits.pptx"), strict: true, text: "heuristic" };
  await assert.rejects(renderPresentation(source([270, 220, 270, 200]), options), /Table columns total 960pt.*856/u);
  for (const widths of [[220, 210, 220, 206], Array(4).fill(undefined)]) {
    const result = await renderPresentation(source(widths), options);
    assert.deepEqual(result.compile.diagnostics, []);
  }
});

test("declared column widths that total less than the frame stretch to fill it in PPTX", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "table-column-stretch-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const outputPath = join(dir, "stretch.pptx");
  await renderPresentation(
    Deck({
      id: "stretch",
      children: Slide({
        id: "s",
        style: { padding: 52 },
        children: Table({
          id: "t",
          columns: [
            { header: "Store", width: 300 },
            { header: "Sales", width: 100 },
          ],
          rows: [["Mill Street", "964"]],
          style: { height: 120 },
        }),
      }),
    }),
    { outputPath, text: "heuristic" },
  );
  const xml = execFileSync("unzip", ["-p", outputPath, "ppt/slides/slide1.xml"], { encoding: "utf8" });
  const widths = [...xml.matchAll(/<a:gridCol w="(\d+)"/gu)].map((match) => Number(match[1]));
  assert.equal(widths.length, 2);
  // 856pt frame (960 - 2 × 52) in EMU, split 3:1.
  const total = widths.reduce((sum, value) => sum + value, 0);
  assert.ok(Math.abs(total - 856 * 12700) < 12700, `columns total ${total} EMU`);
  assert.ok(Math.abs(widths[0] / widths[1] - 3) < 0.01);
});
