import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { compile } from "@pptx-ui/core";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { renderHtml } from "pptx-ui/render-html";
import { renderPptx } from "pptx-ui/render-pptx";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import { rendererConformanceFixture } from "./fixtures/renderer-conformance.mjs";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const matrixPath = join(root, "packages/pptx-ui/docs/renderer-conformance.v1.json");

function interfaceFields(source, name) {
  const match = source.match(new RegExp(`export interface ${name}[^\\{]*\\{([\\s\\S]*?)\\n\\}`, "u"));
  assert.ok(match, `missing ${name} in public types`);
  return [...match[1].matchAll(/^\s{2}(\w+)\??:/gmu)].map((field) => field[1]);
}

test("renderer conformance matrix covers every public visual property and enum variant", async () => {
  const matrix = JSON.parse(await readFile(matrixPath, "utf8"));
  assert.equal(matrix.format, "pptx-ui-renderer-conformance/v1");
  assert.equal(matrix.sourceOfTruth, "LayoutDeck");
  const classifications = new Set(Object.keys(matrix.classifications));
  assert.deepEqual([...classifications].sort(), [
    "exact-layout",
    "native-approximate",
    "preview-equivalent",
    "unsupported",
  ]);
  const ids = matrix.propertyGroups.map((group) => group.id);
  assert.equal(new Set(ids).size, ids.length, "property group ids must be unique");
  for (const group of [...matrix.propertyGroups, ...matrix.variantGroups]) {
    assert.ok(classifications.has(group.classification), `unknown classification ${group.classification}`);
  }
  const approximateGroups = matrix.propertyGroups.filter((group) => group.classification === "native-approximate");
  assert.deepEqual(
    approximateGroups.map((group) => group.artifactFidelity).sort(),
    ["image-fit", "native-chart", "native-slide-state", "native-table", "surface-effects", "viewer-text-metrics"],
    "every native approximation must have a unique artifact-visible reason",
  );
  for (const group of [...matrix.propertyGroups, ...matrix.variantGroups].filter(
    (item) => item.classification === "native-approximate",
  )) {
    assert.equal(
      typeof group.artifactFidelity,
      "string",
      `native approximation ${group.id ?? group.property} lacks artifact metadata`,
    );
  }

  const covered = new Set([
    ...matrix.propertyGroups.flatMap((group) => group.properties),
    ...matrix.variantGroups.map((group) => group.property),
  ]);
  const publicTypes = await readFile(join(root, "packages/core/src/types.ts"), "utf8");
  const excludedBaseStyle = new Set(["allowOverlap", "allowOutside", "readingOrder", "debugLabel"]);
  const expected = [
    ...interfaceFields(publicTypes, "BaseStyle")
      .filter((field) => !excludedBaseStyle.has(field))
      .map((field) => `style.${field}`),
    ...interfaceFields(publicTypes, "TextStyle").map((field) => `text.${field}`),
    ...interfaceFields(publicTypes, "ShapeProps")
      .filter((field) => ["kind", "fill", "stroke", "strokeWidth"].includes(field))
      .map((field) => `shape.${field}`),
    ...interfaceFields(publicTypes, "LineProps")
      .filter((field) => ["color", "width", "dash", "beginArrow", "endArrow", "arrowSize"].includes(field))
      .map((field) => `line.${field}`),
    ...interfaceFields(publicTypes, "ImageProps")
      .filter((field) => ["src", "alt", "fit", "exportAs"].includes(field))
      .map((field) => `image.${field}`),
    ...interfaceFields(publicTypes, "TableProps")
      .filter((field) => !["id", "style", "source", "className"].includes(field))
      .map((field) => `table.${field}`),
    ...interfaceFields(publicTypes, "ChartProps")
      .filter((field) => !["id", "style", "source", "className"].includes(field))
      .map((field) => `chart.${field}`),
    "slide.background",
    "slide.hidden",
  ];
  const aliases = new Map([
    ["slide.background", "background"],
    ["slide.hidden", "hidden"],
  ]);
  for (const property of expected) {
    assert.ok(covered.has(aliases.get(property) ?? property), `renderer conformance matrix is missing ${property}`);
  }

  const variants = new Map(matrix.variantGroups.map((group) => [group.property, group.values]));
  assert.deepEqual(variants.get("shape.kind"), [
    "rect",
    "roundRect",
    "ellipse",
    "triangle",
    "diamond",
    "hexagon",
    "arc",
    "chevron",
  ]);
  assert.deepEqual(variants.get("line.beginArrow"), ["none", "triangle", "stealth", "arrow", "diamond", "oval"]);
  assert.deepEqual(variants.get("line.endArrow"), ["none", "triangle", "stealth", "arrow", "diamond", "oval"]);
  assert.deepEqual(variants.get("line.arrowSize"), ["sm", "md", "lg"]);
  assert.deepEqual(variants.get("chart.legendPos"), ["b", "t", "l", "r"]);
});

test("HTML and PPTX preserve exact frames and the audited preview-equivalent structures", async (t) => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-conformance-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const compiled = compile(rendererConformanceFixture(), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
    lint: false,
  });
  assert.equal(compiled.diagnostics.filter((item) => item.severity === "error").length, 0);

  const htmlPath = join(directory, "conformance.html");
  await renderHtml(compiled.deck, { outputPath: htmlPath, diagnostics: compiled.diagnostics });
  const html = await readFile(htmlPath, "utf8");
  const exactFrame = compiled.deck.slides[0].nodes.find((node) => node.id === "exact-frame")?.frame;
  assert.ok(exactFrame);
  assert.match(
    html,
    new RegExp(
      `data-node-id="exact-frame"[^>]+left:${exactFrame.x}px[^>]+top:${exactFrame.y}px[^>]+width:${exactFrame.width}px[^>]+height:${exactFrame.height}px`,
      "u",
    ),
  );
  assert.match(html, /data-shape-kind="arc"/u);
  assert.match(html, /<path[^>]+ C [^>]+fill="#DDEEFF" stroke="#123456"/u);
  assert.match(html, /data-node-id="arrow-line"[^>]+data-begin-arrow="triangle" data-end-arrow="oval"/u);
  // Arrowheads are drawn as shapes (core's arrowHeadShape), not SVG markers,
  // so every renderer sizes them the same way PowerPoint does.
  assert.match(html, /data-node-id="arrow-line"[^]*?<polygon points="[^"]+" fill="#[0-9A-Fa-f]{6}"[^]*?<circle cx=/u);
  assert.match(html, /data-node-id="theme-table"[^>]+data-preview-fidelity="native-approximate"/u);
  // Headers are unfilled unless `headerFill` is set; a heavier rule separates them.
  assert.doesNotMatch(html, /data-node-id="theme-table"[^]*?data-header-fill=/u);
  assert.match(html, /data-header-color="123456"/u);
  assert.match(html, /data-border-color="654321"/u);
  assert.match(
    html,
    /data-node-id="exact-frame"[^>]+data-preview-fidelity="native-approximate" data-preview-approximations="surface-effects"/u,
  );
  assert.match(html, /data-node-id="exact-frame"[^>]+box-shadow:[^>]+border-radius:12px/u);
  assert.match(
    html,
    /data-node-id="conformance-text"[^>]+data-preview-approximations="viewer-text-metrics"[^>]+data-font-family="Arial" data-font-weight="500" data-natural-width="[\d.]+" data-natural-height="[\d.]+"/u,
  );
  assert.match(
    html,
    /data-node-id="fit-image"[^>]+data-preview-approximations="surface-effects,image-fit"[^>]+data-image-fit="contain"/u,
  );
  assert.match(
    html,
    /id="preview-hidden-notes-slide" data-slide-hidden="true" data-has-notes="true" data-preview-fidelity="native-approximate" data-preview-approximations="native-slide-state"/u,
  );
  assert.match(html, /<span class="slide-flags">Hidden · Notes<\/span>/u);
  assert.match(html, /<aside class="slide-notes" data-native="notes" hidden>Speaker-only conformance note\.<\/aside>/u);
  for (const position of ["b", "t", "l", "r"]) {
    assert.match(
      html,
      new RegExp(
        `data-node-id="legend-${position}"[\\s\\S]*?data-chart-legend="${position}"[\\s\\S]*?data-legend-position="${position}"`,
        "u",
      ),
    );
  }
  assert.match(html, /data-node-id="legend-b"[\s\S]*?data-legend-position="b"><rect x="61.35" y="157"/u);
  assert.match(html, /data-node-id="legend-t"[\s\S]*?data-legend-position="t"><rect x="61.35" y="24"/u);
  assert.match(html, /data-node-id="legend-l"[\s\S]*?data-legend-position="l"><rect x="6.00" y="22"/u);
  assert.match(html, /data-node-id="legend-r"[\s\S]*?data-legend-position="r"><rect x="139.00" y="22"/u);

  const pptxPath = join(directory, "conformance.pptx");
  const rendered = await renderPptx(compiled.deck, { outputPath: pptxPath, writeManifest: true });
  const slideXml = execFileSync("unzip", ["-p", pptxPath, "ppt/slides/slide1.xml"], { encoding: "utf8" });
  const emu = (points) => Math.round(points * 12_700);
  assert.match(
    slideXml,
    new RegExp(
      `name="exact-frame__surface"[\\s\\S]*?<a:off x="${emu(exactFrame.x)}" y="${emu(exactFrame.y)}"\\/>[\\s\\S]*?<a:ext cx="${emu(exactFrame.width)}" cy="${emu(exactFrame.height)}"\\/>`,
      "u",
    ),
  );
  assert.match(slideXml, /name="shape-arc"[\s\S]*?<a:custGeom/u);
  assert.match(slideXml, /name="shape-arc"[\s\S]*?<a:solidFill><a:srgbClr val="DDEEFF"/u);
  assert.match(
    slideXml,
    /name="arrow-line"[\s\S]*?<a:headEnd type="triangle" w="med" len="med"\/>[\s\S]*?<a:tailEnd type="oval" w="med" len="med"\/>/u,
  );
  assert.match(
    slideXml,
    /name="arrow-line"[\s\S]*?<a:ln w="\d+" cap="rnd">[\s\S]*?<a:custDash><a:ds d="400000" sp="400000"\/><\/a:custDash><a:round\/>/u,
    "dashed lines get round caps and a dash pattern matching the preview",
  );
  assert.match(slideXml, /name="exact-frame__surface"[\s\S]*?<a:prstGeom prst="roundRect"[\s\S]*?<a:outerShdw/u);
  assert.match(slideXml, /name="conformance-text"[\s\S]*?<a:latin typeface="Arial"/u);
  assert.match(slideXml, /name="fit-image" descr="Image fitting proof"[\s\S]*?<a:blip r:embed=/u);
  assert.match(slideXml, /ABCDEF/u);
  assert.match(slideXml, /123456/u);
  assert.match(slideXml, /654321/u);

  const entries = execFileSync("unzip", ["-Z1", pptxPath], { encoding: "utf8" }).trim().split("\n");
  const hiddenSlideXml = execFileSync("unzip", ["-p", pptxPath, "ppt/slides/slide2.xml"], { encoding: "utf8" });
  assert.match(hiddenSlideXml, /<p:sld[^>]+show="0"/u);
  const notesEntries = entries.filter((entry) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/u.test(entry));
  assert.ok(notesEntries.length > 0);
  const notesXml = notesEntries
    .map((entry) => execFileSync("unzip", ["-p", pptxPath, entry], { encoding: "utf8" }))
    .join("\n");
  assert.match(notesXml, /Speaker-only conformance note\./u);
  assert.ok(entries.some((entry) => /^ppt\/media\/image[-\d]+\.png$/u.test(entry)));
  const chartEntries = entries.filter((entry) => /^ppt\/charts\/chart\d+\.xml$/u.test(entry));
  assert.equal(chartEntries.length, 4);
  const legendPositions = chartEntries.map((entry) => {
    const chartXml = execFileSync("unzip", ["-p", pptxPath, entry], { encoding: "utf8" });
    return chartXml.match(/<c:legendPos val="([btlr])"\/>/u)?.[1];
  });
  assert.deepEqual(legendPositions.sort(), ["b", "l", "r", "t"]);

  const manifest = JSON.parse(await readFile(rendered.manifestPath, "utf8"));
  assert.deepEqual(manifest.rendererConformance, {
    matrix: "pptx-ui-renderer-conformance/v1",
    sourceOfTruth: "LayoutDeck",
  });
  const manifestSlide = manifest.slides.find((slide) => slide.id === "conformance-slide");
  const hiddenSlide = manifest.slides.find((slide) => slide.id === "hidden-notes-slide");
  assert.deepEqual(
    {
      hidden: hiddenSlide.hidden,
      hasNotes: hiddenSlide.hasNotes,
      fidelity: hiddenSlide.previewFidelity,
      reasons: hiddenSlide.previewApproximations,
    },
    { hidden: true, hasNotes: true, fidelity: "native-approximate", reasons: ["native-slide-state"] },
  );
  const nodeReasons = new Map(manifestSlide.nodes.map((node) => [node.id, node.previewApproximations ?? []]));
  assert.deepEqual(nodeReasons.get("exact-frame"), ["surface-effects"]);
  assert.deepEqual(nodeReasons.get("conformance-text"), ["viewer-text-metrics"]);
  assert.deepEqual(nodeReasons.get("fit-image"), ["surface-effects", "image-fit"]);
  assert.deepEqual(nodeReasons.get("theme-table"), ["native-table"]);
  for (const position of ["b", "t", "l", "r"])
    assert.deepEqual(nodeReasons.get(`legend-${position}`), ["native-chart"]);
});
