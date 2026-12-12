import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import JSZip from "jszip";
import sharp from "sharp";
import { applyDeckPatch, serializeRawElement, toDeckSpec, toDeckSpecWithSourceMap } from "@pptx-ui/core";
import { Box, Chart, Deck, Slide, Text, compilePresentation, renderToPptx } from "pptx-ui/export";
import { renderChartSvg } from "pptx-ui/render-html";
import { DeckSourceLoader } from "../packages/cli/dist/source-loader.js";

const options = { layout: "static", text: "heuristic" } as const;

test("undo preserves numeric and mixed text children across JSON transport", () => {
  for (const children of [42, ["Total ", 42], []]) {
    const source = Deck({ id: "deck", children: Slide({ id: "slide", children: Text({ id: "text", children }) }) });
    const edit = applyDeckPatch(source, {
      schemaVersion: 1,
      id: "edit",
      baseRevision: toDeckSpec(source).provenance.revision,
      operations: [{ type: "set-text", targetId: "text", text: "updated" }],
    });
    const undo = applyDeckPatch(edit.root, JSON.parse(JSON.stringify(edit.inverse)));
    assert.equal(undo.revision, edit.previousRevision);
  }
});

test("a full pie or doughnut paints the chart while preserving the doughnut hole", async () => {
  for (const kind of ["pie", "doughnut"] as const) {
    const chart = Chart({
      id: "chart",
      kind,
      showLegend: false,
      categories: ["none", "all"],
      series: [{ name: "Total", values: [0, 100] }],
      style: { width: 240, height: 180 },
    });
    const { deck } = await compilePresentation(Deck({ children: Slide({ children: chart }) }), options);
    const node = deck.slides[0]?.nodes[0];
    assert.ok(node);
    const svg = renderChartSvg(node);
    const { data, info } = await sharp(Buffer.from(svg)).ensureAlpha().raw().toBuffer({ resolveWithObject: true });
    const alpha = (x: number, y: number) => data[(Math.floor(y) * info.width + Math.floor(x)) * 4 + 3];
    assert.equal(alpha(info.width / 2, info.height / 2), kind === "pie" ? 255 : 0);
    assert.ok(data.some((byte, index) => index % 4 === 3 && byte === 255));
  }
});

test("opacity groups retain native children and deterministic package bytes", async () => {
  const source = Deck({
    id: "deck",
    children: Slide({
      id: "slide",
      children: Box({
        id: "hidden",
        style: { opacity: 0 },
        children: Box({
          id: "half",
          style: { opacity: 0.5 },
          children: Text({ id: "title", children: "Private draft" }),
        }),
      }),
    }),
  });
  const first = await renderToPptx(source, options);
  assert.deepEqual(first.bytes, (await renderToPptx(source, options)).bytes);
  const part = (await JSZip.loadAsync(first.bytes)).file("ppt/slides/slide1.xml");
  assert.ok(part);
  assert.match(
    await part.async("string"),
    /name="hidden" hidden="1"[\s\S]*?<p:grpSp>[\s\S]*?name="half"[\s\S]*?<a:alphaModFix amt="50000"\/>[\s\S]*?name="title"[\s\S]*?<a:t>Private draft<\/a:t>[\s\S]*?<\/p:grpSp><\/p:grpSp>/u,
  );
});

test("native JS preview tracks transitive imports and reloads changed values", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-js-preview-"));
  try {
    const loader = new DeckSourceLoader();
    const entry = join(directory, "deck.mjs");
    const data = join(directory, "title.cjs");
    await writeFile(
      entry,
      `import { Deck, Slide, Text } from ${JSON.stringify(import.meta.resolve("@pptx-ui/core/jsx"))}; import title from "./report.cjs"; export default Deck({children:Slide({children:Text({children:title})})});`,
    );
    await writeFile(join(directory, "report.cjs"), 'module.exports = require("./title.cjs");');
    for (const title of ["First result", "New result"]) {
      await writeFile(data, `module.exports = ${JSON.stringify(title)};`);
      const watched = new Set<string>();
      const deck = serializeRawElement(await loader.load(entry, (file) => watched.add(file)));
      assert.ok(JSON.stringify(deck).includes(title));
      assert.ok([...watched].some((path) => path.endsWith("/title.cjs")));
    }
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("the installed React adapter maps a keyed component call and its primitive through the TSX loader", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-react-provenance-"));
  try {
    await writeFile(
      join(directory, "label.tsx"),
      'import {Text} from "pptx-ui";\nexport function Label(){return <Text id="label">Result</Text>;}',
    );
    const entry = join(directory, "report.tsx");
    await writeFile(
      entry,
      'import {Deck,Slide} from "pptx-ui";\nimport {Label} from "./label.tsx";\nexport default <Deck id="deck"><Slide id="slide"><Label key="stable"/></Slide></Deck>;',
    );
    const fileHashes: Record<string, string> = {};
    for (const file of ["label.tsx", "report.tsx"]) {
      fileHashes[file] = createHash("sha256")
        .update(await readFile(join(directory, file)))
        .digest("hex");
    }
    const { document, sourceMap } = toDeckSpecWithSourceMap(await new DeckSourceLoader().load(entry), { fileHashes });
    const record = sourceMap.sources.label;
    assert.equal(document.structure.nodes.label?.key, "stable");
    assert.equal(record?.authored?.file, "label.tsx");
    assert.equal(record?.authored?.startLine, 2);
    assert.equal(record?.invocation?.file, "report.tsx");
    assert.equal(record?.invocation?.startLine, 3);
    assert.equal(record?.invocation?.component, "Label");
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("a CSS keyword fontWeight fails instead of silently rendering regular weight", async () => {
  const deck = Deck({
    children: Slide({
      children: Text({ id: "label", style: { fontWeight: "bold" as unknown as 700 }, children: "Bold?" }),
    }),
  });
  await assert.rejects(compilePresentation(deck, options), /Unknown fontWeight "bold".*700 for bold/u);
});
