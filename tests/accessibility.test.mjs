import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import { chartSummary, compile, readingOrderConflicts, slideAccessibility } from "@pptx-ui/core";
import { Box, Chart, Deck, Image, Slide, Text } from "@pptx-ui/core/jsx";
import { toHtml, toPptx } from "pptx-ui";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { renderPresentation } from "pptx-ui/node";
import { HeuristicTextMeasurer } from "pptx-ui/text";

const options = { layoutEngine: new StaticLayoutEngine(), textMeasurer: new HeuristicTextMeasurer() };
const PIXEL =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";

function deck() {
  return Deck({
    id: "a11y",
    children: [
      Slide({
        id: "visible",
        children: [
          Text({ id: "visible-title", role: "title", children: "Revenue grew" }),
          Text({ id: "visible-body", children: "Every region beat plan." }),
        ],
      }),
      Slide({
        id: "named",
        title: "Regional chart",
        children: Chart({ id: "named-chart", categories: ["Q1", "Q2"], series: [{ name: "North", values: [1, 2] }] }),
      }),
      Slide({ id: "untitled", children: Text({ id: "untitled-body", children: "No title anywhere" }) }),
    ],
  });
}

const codes = (diagnostics, code) => diagnostics.filter((item) => item.code === code);

test("every slide resolves a title source", () => {
  const { deck: layout } = compile(deck(), options);
  assert.deepEqual(
    layout.slides.map((slide) => slideAccessibility(slide).titleSource),
    ["text", "hidden", "missing"],
  );
  assert.equal(slideAccessibility(layout.slides[0]).titleNodeId, "visible-title");
});

test("lint reports a slide with no title, and only that slide", () => {
  const { diagnostics } = compile(deck(), options);
  const missing = codes(diagnostics, "a11y/missing-slide-title");
  assert.deepEqual(
    missing.map((item) => item.slideId),
    ["untitled"],
  );
});

test("PPTX marks the visible title, and adds an off-slide title for <Slide title>", async () => {
  const zip = await JSZip.loadAsync(await toPptx(deck(), { layout: "static", text: "heuristic" }));
  const slide1 = await zip.file("ppt/slides/slide1.xml").async("string");
  assert.match(
    slide1,
    /name="visible-title"><\/p:cNvPr><p:cNvSpPr><a:spLocks noGrp="1"\/><\/p:cNvSpPr><p:nvPr><p:ph type="title"\/>/u,
  );
  assert.equal(slide1.match(/<p:ph type="title"\/>/gu).length, 1);

  const slide2 = await zip.file("ppt/slides/slide2.xml").async("string");
  assert.match(
    slide2,
    /name="named--accessible-title"[\s\S]*?<p:ph type="title"\/>[\s\S]*?<a:off x="0" y="-\d+"\/>[\s\S]*?Regional chart/u,
  );
  assert.match(slide2, /descr="Bar chart of North from Q1 to Q2\."/u);

  const slide3 = await zip.file("ppt/slides/slide3.xml").async("string");
  assert.doesNotMatch(slide3, /<p:ph /u);
});

test("chart alt overrides the generated summary everywhere", async () => {
  const source = Deck({
    id: "chart-alt",
    children: Slide({
      id: "s",
      title: "Chart",
      children: Chart({
        id: "c",
        title: "Orders",
        alt: "Online orders doubled while store orders held steady.",
        categories: ["Jul", "Oct"],
        series: [{ name: "Online", values: [1, 2] }],
      }),
    }),
  });
  const zip = await JSZip.loadAsync(await toPptx(source, { layout: "static", text: "heuristic" }));
  assert.match(await zip.file("ppt/slides/slide1.xml").async("string"), /descr="Online orders doubled/u);
  assert.match(
    await toHtml(source, { layout: "static", text: "heuristic" }),
    /role="img" aria-label="Online orders doubled/u,
  );
  assert.equal(
    chartSummary({
      kind: "bar",
      stacked: true,
      title: "Sales",
      categories: ["W1", "W6"],
      series: [
        { name: "A", values: [] },
        { name: "B", values: [] },
      ],
    }),
    "Sales: stacked bar chart of A, B from W1 to W6.",
  );
});

test("a chart without alt or title gets an informational summary diagnostic", () => {
  const { diagnostics } = compile(deck(), options);
  const info = codes(diagnostics, "a11y/chart-summary");
  assert.equal(info.length, 1);
  assert.equal(info[0].severity, "info");
});

test("decorative images need no alt and are flagged for screen readers to skip", async () => {
  const source = Deck({
    id: "decorative",
    children: Slide({
      id: "s",
      title: "Texture",
      children: [
        Image({ id: "texture", src: PIXEL, alt: "", decorative: true, style: { width: 40, height: 40 } }),
        Image({ id: "photo", src: PIXEL, alt: "", style: { width: 40, height: 40 } }),
      ],
    }),
  });
  const { diagnostics } = compile(source, options);
  assert.deepEqual(
    codes(diagnostics, "a11y/missing-alt").map((item) => item.nodeId),
    ["photo"],
  );
  const zip = await JSZip.loadAsync(await toPptx(source, { layout: "static", text: "heuristic" }));
  const xml = await zip.file("ppt/slides/slide1.xml").async("string");
  const texture = /<p:pic>(?:(?!<\/p:pic>)[\s\S])*?name="texture"[\s\S]*?<\/p:pic>/u.exec(xml)?.[0] ?? "";
  assert.match(texture, /<adec:decorative [^>]*val="1"\/>/u);
  const photo = /<p:pic>(?:(?!<\/p:pic>)[\s\S])*?name="photo"[\s\S]*?<\/p:pic>/u.exec(xml)?.[0] ?? "";
  assert.doesNotMatch(photo, /decorative/u);
});

test("reading order that contradicts position is reported unless the region declares source order", () => {
  const conflicting = (readingOrder) =>
    Deck({
      id: "order",
      layout: { width: 400, height: 300 },
      children: Slide({
        id: "s",
        title: "Order",
        style: { padding: 0 },
        children: Box({
          id: "region",
          style: { width: 400, height: 300, position: "relative", ...(readingOrder ? { readingOrder } : {}) },
          children: [
            Text({
              id: "body",
              style: { position: "absolute", left: 0, top: 120, width: 300, height: 30 },
              children: "Body",
            }),
            Text({
              id: "heading",
              style: { position: "absolute", left: 0, top: 20, width: 300, height: 30 },
              children: "Heading",
            }),
          ],
        }),
      }),
    });
  const visual = compile(conflicting(), options);
  const warnings = codes(visual.diagnostics, "a11y/reading-order");
  assert.equal(warnings.length, 1);
  assert.equal(warnings[0].nodeId, "heading");
  assert.equal(readingOrderConflicts(visual.deck.slides[0]).length, 1);

  const declared = compile(conflicting("source"), options);
  assert.equal(codes(declared.diagnostics, "a11y/reading-order").length, 0);
});

test("the manifest records title source and reading order by id, never deck text", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-a11y-"));
  try {
    const result = await renderPresentation(deck(), {
      outputPath: join(directory, "deck.pptx"),
      layout: "static",
      text: "heuristic",
    });
    const manifest = JSON.parse(await readFile(result.manifestPath, "utf8"));
    assert.deepEqual(manifest.slides[0].accessibility, {
      titleSource: "text",
      titleNodeId: "visible-title",
      readingOrder: ["visible-title", "visible-body"],
    });
    assert.equal(manifest.slides[1].accessibility.titleSource, "hidden");
    assert.doesNotMatch(JSON.stringify(manifest), /Revenue grew|Every region/u);
    const html = await readFile(result.previewPath, "utf8");
    assert.match(html, /aria-label="Slide 1: Revenue grew"/u);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});
