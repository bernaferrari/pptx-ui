import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import sharp from "sharp";
import JSZip from "jszip";
import { compile } from "@pptx-ui/core";
import { Box, Chart, Deck, Image, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine, YogaLayoutEngine } from "pptx-ui/layout";
import { renderHtml } from "pptx-ui/render-html";
import { renderPptx } from "pptx-ui/render-pptx";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "pptx-ui/text";

function layout(children, compatibility = "portable") {
  return compile(
    Deck({
      id: "test-deck",
      compatibility,
      layout: { width: 960, height: 540 },
      children: Slide({ id: "slide", style: { padding: 0 }, children }),
    }),
    {
      layoutEngine: new StaticLayoutEngine(),
      textMeasurer: new HeuristicTextMeasurer(),
    },
  ).deck;
}

async function directory(t) {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-geometry-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return dir;
}

async function renderArtifacts(deck, dir) {
  const htmlPath = join(dir, "deck.html");
  const pptxPath = join(dir, "deck.pptx");
  await renderHtml(deck, { outputPath: htmlPath });
  await renderPptx(deck, { outputPath: pptxPath });
  const zip = await JSZip.loadAsync(await readFile(pptxPath));
  return { html: await readFile(htmlPath, "utf8"), zip };
}

test("intrinsic and single-line labels keep one native line while other fixed widths wrap", async (t) => {
  const children = ["intrinsic", "explicit", "single"].map((id) =>
    Text({
      id,
      role: "heading",
      children: "PLAYER B · 3",
      style: {
        fontSize: 18,
        ...(id !== "intrinsic" ? { width: 180 } : {}),
        ...(id === "single" ? { maxLines: 1 } : {}),
      },
    }),
  );
  for (const compatibility of ["portable", "native"]) {
    const source = Deck({
      id: "labels",
      compatibility,
      children: Slide({
        id: "players",
        children: Box({ id: "hand", style: { width: 206, alignItems: "center" }, children }),
      }),
    });
    const { deck } = compile(source, {
      layoutEngine: await YogaLayoutEngine.create(),
      textMeasurer: new SkiaTextMeasurer(),
      strict: true,
    });
    const { zip } = await renderArtifacts(deck, await directory(t));
    const xml = await zip.file("ppt/slides/slide1.xml").async("string");
    const shapes = xml.match(/<p:sp>[\s\S]*?<\/p:sp>/gu);
    for (const [id, wrap] of [
      ["intrinsic", "none"],
      ["explicit", "square"],
      ["single", "none"],
    ]) {
      const shape = shapes.find((item) => item.includes(`name="${id}"`));
      assert.ok(shape.includes(`wrap="${wrap}"`));
      assert.ok(shape.includes("<a:t>PLAYER B · 3</a:t>"));
    }
  }
});

test("PowerPoint crops cover images and centers contain images at the original aspect ratio", async (t) => {
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><rect width="200" height="100" fill="red"/></svg>';
  const png = await sharp(Buffer.from(svg)).png().toBuffer();
  const src = "data:image/png;base64," + png.toString("base64");
  for (const profile of ["portable", "native"]) {
    const dir = await directory(t);
    const children = ["cover", "contain", "fill"].map((fit) =>
      Image({
        id: fit,
        fit,
        src,
        alt: fit,
        style: { position: "absolute", top: 0, left: 0, width: 100, height: 100 },
      }),
    );
    const { zip } = await renderArtifacts(layout(children, profile), dir);
    const xml = await zip.file("ppt/slides/slide1.xml").async("string");
    const [cover, contain, fill] = xml.match(/<p:pic>[\s\S]*?<\/p:pic>/gu);
    assert.match(cover, /<a:srcRect l="25000" r="25000" t="0" b="0"\/>/u);
    assert.match(cover, /<a:ext cx="1270000" cy="1270000"\/>/u);
    assert.match(contain, /<a:off x="0" y="317500"\/>\s*<a:ext cx="1270000" cy="635000"\/>/u);
    assert.match(fill, /<a:off x="0" y="0"\/>\s*<a:ext cx="1270000" cy="1270000"\/>/u);
    assert.ok(zip.file(/ppt\/media\/.*\.png$/u).length > 0);
  }
});

test("only the table owning a pagination policy splits, including inside a layout container", async (t) => {
  for (const continueHeader of [true, false]) {
    const dir = await directory(t);
    const children = [
      Table({ id: "summary", columns: [{ header: "Summary" }], rows: [["one"], ["two"]] }),
      Box({
        id: "panel",
        children: Table({
          id: "revenue",
          columns: [{ header: "Revenue" }],
          rows: [["First"], ["Last"]],
          pagination: { rowsPerPage: 1, splitPolicy: "split", continueHeader },
        }),
      }),
    ];
    const deck = layout(children);
    assert.equal(deck.slides.length, 2);
    assert.equal(deck.slides[0].nodes[0].table.rows.length, 2);
    const { html, zip } = await renderArtifacts(deck, dir);
    const continuation = html.slice(html.indexOf('id="preview-slide-cont-1"'));
    const xml = await zip.file("ppt/slides/slide2.xml").async("string");
    for (const output of [continuation, xml]) {
      assert.equal(output.match(/>Revenue</gu)?.length ?? 0, Number(continueHeader));
      assert.equal(output.match(/>Last</gu)?.length, 1);
      assert.doesNotMatch(output, />First<|>Summary</u);
    }
  }
});

test("HTML Cartesian charts preserve signed values and use a shared scale for stacked series", async (t) => {
  const dir = await directory(t);
  const chart = (kind, values, options = {}) =>
    Chart({
      id: kind,
      kind,
      categories: ["A", "B"],
      series: values.map((points, i) => ({ name: "Series " + i, values: points })),
      style: { width: 240, height: 180 },
      ...options,
    });
  const charts = [
    chart(
      "bar",
      [
        [2, 20],
        [-1, -10],
      ],
      { stacked: true },
    ),
    chart("line", [[-4, -1]]),
    chart(
      "area",
      [
        [1, 1],
        [2, 2],
      ],
      { stacked: true },
    ),
    chart("scatter", [[-4, -1]], { xs: [-2, 2] }),
  ];
  const outputPath = join(dir, "charts.html");
  await renderHtml(layout(charts), { outputPath });
  const html = await readFile(outputPath, "utf8");
  const bars = [
    ...html.matchAll(/<rect class="chart-bar chart-bar-stacked"[^>]*? y="([^"]+)"[^>]*? height="([^"]+)"/gu),
  ];
  const [short, tall, negativeShort, negativeTall] = bars;
  assert.ok(Math.abs(Number(tall[2]) / Number(short[2]) - 10) < 0.1);
  assert.ok(Math.abs(Number(negativeTall[2]) / Number(negativeShort[2]) - 10) < 0.1);
  assert.ok(Math.abs(Number(short[1]) + Number(short[2]) - Number(negativeShort[1])) < 0.02);
  const linePoints = html
    .match(/<polyline fill="none"[^>]*points="([^"]+)"/u)[1]
    .split(" ")
    .map((point) => point.split(",").map(Number));
  assert.ok(linePoints[0][1] > linePoints[1][1]);
  const areas = [...html.matchAll(/<polygon class="chart-area"[^>]*points="([^"]+)"/gu)].map((match) =>
    match[1].split(" "),
  );
  assert.equal(areas[1][3], areas[0][0], "upper series starts where the lower series ends");
  assert.notEqual(areas[1][0], areas[0][0]);
  const dots = [...html.matchAll(/class="chart-scatter-dot"[^>]*cx="([^"]+)" cy="([^"]+)"/gu)];
  assert.ok(Number(dots[0][1]) >= 0 && Number(dots[0][1]) < Number(dots[1][1]));
  assert.ok(Number(dots[0][2]) > Number(dots[1][2]));
});

test("table data follows column alignment unless a cell overrides it", async (t) => {
  const table = Table({
    id: "visits",
    columns: [{ header: "Visits", align: "right" }],
    rows: [["610"], [{ text: "No count", align: "center" }]],
  });
  for (const profile of ["native", "portable"]) {
    const { html, zip } = await renderArtifacts(layout(table, profile), await directory(t));
    assert.match(html, /<td[^>]*text-align:right[^>]*>610<\/td>/u);
    assert.match(html, /<td[^>]*text-align:center[^>]*>No count<\/td>/u);
    const xml = await zip.file("ppt/slides/slide1.xml").async("string");
    const cells = xml.match(/<a:tc>[\s\S]*?<\/a:tc>/gu);
    assert.match(cells[0], /algn="r"/u);
    assert.match(cells[1], /algn="r"/u);
    assert.match(cells[2], /algn="ctr"/u);
  }
});
