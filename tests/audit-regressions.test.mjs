import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import sharp from "sharp";
import {
  applyDeckPatch,
  compile,
  ENCODED_ELEMENT_KEY,
  generatePrimitiveTsx,
  isDeckSpec,
  serializeRawElement,
  toDeckSpec,
} from "@pptx-ui/core";
import { readImageFile } from "@pptx-ui/core/image-files";
import { DeckSourceLoader, validateRegistry } from "@pptx-ui/cli";
import { compilePresentation } from "pptx-ui/export";
import { Box, Chart, Connector, Deck, Image, Line, Row, Shape, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { analyzeTsxWriteback, applyTsxTextEdits } from "@pptx-ui/mcp/tsx-writeback";
import { renderHtmlDocument } from "pptx-ui/render-html";
import { renderSlideImage } from "@pptx-ui/mcp/render-image";
import { inspectPptxZip, prepareImage, readImageDimensions, renderPptxBytes } from "pptx-ui/render-pptx";
import { compileClassName, transformTailwindTree } from "@pptx-ui/core/tailwind";
import { HeuristicTextMeasurer } from "pptx-ui/text";

const repoRoot = resolve(fileURLToPath(new URL("..", import.meta.url)));

const staticEngines = { layoutEngine: new StaticLayoutEngine(), textMeasurer: new HeuristicTextMeasurer() };
const svg =
  '<svg xmlns="http://www.w3.org/2000/svg" width="32" height="32"><rect width="32" height="32" fill="#347856"/></svg>';

test("portable artifact revisions match their inverse and reject patches without a revision", () => {
  const root = Deck({
    id: "deck",
    children: Slide({ id: "slide", children: [Box({}), Text({ id: "title", children: "Before" })] }),
  });
  const patch = {
    schemaVersion: 1,
    id: "edit-title",
    operations: [{ type: "set-text", targetId: "title", text: "After" }],
  };
  assert.throws(() => applyDeckPatch(root, patch), /revision conflict/iu);
  const start = toDeckSpec(root);
  const edit = applyDeckPatch(root, { ...patch, baseRevision: start.provenance.revision });
  assert.equal(edit.revision, edit.document.provenance.revision);
  const undone = applyDeckPatch(JSON.parse(JSON.stringify(edit.document)), edit.inverse);
  assert.equal(undone.revision, start.provenance.revision);
});

test("DeckSpec requires a single parent for each semantic node", () => {
  const document = toDeckSpec(
    Deck({
      id: "deck",
      children: Slide({
        id: "slide",
        children: [Box({ id: "left", children: Text({ id: "left-label", children: "Left" }) }), Box({ id: "right" })],
      }),
    }),
  );
  const sharedChild = structuredClone(document);
  sharedChild.structure.nodes.right.childIds.push("left-label");
  assert.equal(isDeckSpec(sharedChild), false);
});

test("utility widths, opacity, invalid negatives, and small authored text agree with the compiler", () => {
  assert.equal(compileClassName("border-2 opacity-1").style.borderWidth, 2);
  assert.equal(compileClassName("border-2 opacity-1").style.opacity, 0.01);
  for (const name of [
    "toString",
    "bg-constructor",
    "bg-bad",
    "-bg-card",
    "p-[-1]",
    "z-[]",
    "w-[-10]",
    "opacity-[-50]",
  ]) {
    assert.throws(() => compileClassName(name), /Tailwind|utility/u);
  }
  const result = compile(
    Deck({
      children: Slide({
        id: "slide",
        children: Text({ id: "label", style: { fontSize: 10 }, children: "Short" }),
      }),
    }),
    staticEngines,
  );
  assert.equal(result.deck.slides[0].nodes[0].text.fontSize, 10);
  assert.ok(result.diagnostics.some(({ code }) => code === "text/small-font"));
});

test("project image resolution accepts real images and rejects paths outside the project", async (t) => {
  const temporary = await mkdtemp(join(tmpdir(), "pptx-ui-image-files-"));
  t.after(() => rm(temporary, { recursive: true, force: true }));
  const project = join(temporary, "project");
  await mkdir(project);
  await writeFile(join(project, "..mark.svg"), svg);
  await writeFile(join(temporary, "outside.svg"), svg);
  await symlink(join(temporary, "outside.svg"), join(project, "linked.svg"));
  assert.equal((await readImageFile(project, "..mark.svg")).mediaType, "image/svg+xml");
  await assert.rejects(() => readImageFile(project, "linked.svg"), /outside the project/u);
});

test("native export embeds a sharp-rendered SVG fallback and preserves editable paragraphs and table cells", async () => {
  const source = Deck({
    id: "deck",
    compatibility: "native",
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "slide",
      section: "Results & methods",
      children: [
        Text({
          id: "wrap",
          children: "This authored sentence occupies multiple lines when the box is narrow.",
          style: { width: 150, height: 95, fontSize: 16 },
        }),
        Image({
          id: "mark",
          src: `data:image/svg+xml;base64,${Buffer.from(svg).toString("base64")}`,
          exportAs: "native",
          alt: "Green mark",
          style: { width: 32, height: 32, borderRadius: 4 },
        }),
        Table({
          id: "column-alignment",
          columns: [{ header: "Name" }, { header: "Count", align: "right" }],
          header: true,
          rows: [
            ["Seeds", "42"],
            ["Soil", ""],
          ],
          style: { width: 200, height: 100, minHeight: 0 },
        }),
      ],
    }),
  });
  const result = compile(source, staticEngines);
  assert.ok(result.deck.slides[0].nodes[0].text.lines.length > 1);
  const { bytes, convertedAssets } = await renderPptxBytes(result.deck);
  assert.deepEqual(convertedAssets, []);
  const zip = await JSZip.loadAsync(bytes);
  assert.equal(zip.file(/^ppt\/media\/[^/]+\.svg$/u).length, 1);
  const [fallback] = zip.file(/^ppt\/media\/[^/]+\.png$/u);
  assert.ok(fallback);
  const { data, info } = await sharp(await fallback.async("nodebuffer"))
    .raw()
    .toBuffer({ resolveWithObject: true });
  assert.equal(info.width, 32);
  assert.deepEqual([...data.subarray(0, 3)], [52, 120, 86]);
  const slide = await zip.file("ppt/slides/slide1.xml").async("string");
  assert.match(slide, /<a:t>This authored sentence occupies multiple lines when the box is narrow\.<\/a:t>/u);
  assert.match(slide, /name="mark"[\s\S]*?<a:prstGeom prst="roundRect"/u);
  assert.match(slide, /<a:pPr[^>]*alg?n="r"[\s\S]*?<a:t>42<\/a:t>/u);
  assert.match(await zip.file("ppt/presentation.xml").async("string"), /name="Results &amp; methods"/u);
});

test("PPTX text padding maps [top, right, bottom, left] to OOXML [tIns, rIns, bIns, lIns]", async () => {
  const source = Deck({
    id: "padding-deck",
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "slide",
      children: Text({
        id: "padded",
        style: { width: 300, height: 120, padding: [4, 8, 12, 20] },
        children: "Asymmetric",
      }),
    }),
  });
  const { deck } = compile(source, staticEngines);
  const { bytes } = await renderPptxBytes(deck);
  const zip = await JSZip.loadAsync(bytes);
  const slideXml = await zip.file("ppt/slides/slide1.xml").async("string");
  const bodyPr = /<a:bodyPr\b[^>]*>/u.exec(slideXml)?.[0] ?? "";
  assert.match(bodyPr, /\blIns="254000"/u, `expected lIns=20pt (254000 EMU), got ${bodyPr}`);
  assert.match(bodyPr, /\brIns="101600"/u, `expected rIns=8pt (101600 EMU), got ${bodyPr}`);
  assert.match(bodyPr, /\bbIns="152400"/u, `expected bIns=12pt (152400 EMU), got ${bodyPr}`);
  assert.match(bodyPr, /\btIns="50800"/u, `expected tIns=4pt (50800 EMU), got ${bodyPr}`);
});

test("CLI accepts --verbose without ERR_PARSE_ARGS_UNKNOWN_OPTION", () => {
  const bin = resolve(repoRoot, "packages/cli/bin.mjs");
  const out = execFileSync(process.execPath, [bin, "help", "--verbose"], { encoding: "utf8" });
  assert.match(out, /PPTX UI/u);
});

test("tsx-codegen handles nested encoded elements in linear time and rejects malformed shapes", () => {
  let nested = { [ENCODED_ELEMENT_KEY]: true, type: "text", props: { id: "leaf" }, children: ["hi"] };
  for (let depth = 0; depth < 24; depth += 1) {
    nested = { [ENCODED_ELEMENT_KEY]: true, type: "box", props: { id: `b-${depth}` }, children: [nested] };
  }
  const base = toDeckSpec(Deck({ id: "deck", children: Slide({ id: "slide" }) }));
  const deepDoc = structuredClone(base);
  deepDoc.structure.nodes.deck.props.masters = [{ name: "m", children: [nested] }];
  const start = performance.now();
  const generated = generatePrimitiveTsx(deepDoc);
  assert.equal(generated.ok, true);
  assert.ok(performance.now() - start < 2_000, "nested encoded elements should not blow up exponentially");

  const malformed = structuredClone(base);
  malformed.structure.nodes.deck.props.masters = [
    { name: "m", children: [{ [ENCODED_ELEMENT_KEY]: true, type: "text", props: "bad", children: "bad" }] },
  ];
  const invalid = generatePrimitiveTsx(malformed);
  assert.equal(invalid.ok, false);
  assert.equal(invalid.diagnostics.length, 1);
});

test("tsx-writeback supports non-identifier pattern keys across repeated edits, negative numbers, and layout aliases", () => {
  const sourceText = `import { Deck, Row, Slide, Text } from "pptx-ui";
import { CustomGrid } from "./custom";
export const deck = (
  <Deck id="d">
    <Slide id="s">
      <Row id="r" role="content" offset={-10}>
        <Text id="n">{-42}</Text>
      </Row>
      <CustomGrid id="grid" items={[{ id: "item-0", "foo-bar": "before", count: -5 }]} />
    </Slide>
  </Deck>
);
`;
  const rowDeck = Deck({
    id: "d",
    children: Slide({
      id: "s",
      children: [
        Row({ id: "r", role: "content", offset: -10, children: Text({ id: "n", children: "-42" }) }),
        Box({ id: "grid", children: Text({ id: "grid--item-0", children: "before" }) }),
      ],
    }),
  });
  const document = toDeckSpec(rowDeck);
  const makeSourceMap = (text) => {
    const fileHash = createHash("sha256").update(text).digest("hex");
    return {
      schemaVersion: 1,
      format: "pptx-ui-source-map/v1",
      deckRevision: document.provenance.revision,
      sources: {
        r: { authored: { file: "deck.tsx", startLine: 6, startColumn: 7, kind: "primitive", fileHash } },
        n: { authored: { file: "deck.tsx", startLine: 7, startColumn: 9, kind: "primitive", fileHash } },
        "grid--item-0": {
          authored: { file: "deck.tsx", startLine: 9, startColumn: 7, kind: "primitive", fileHash },
          invocation: {
            file: "deck.tsx",
            startLine: 9,
            startColumn: 7,
            kind: "component-invocation",
            component: "CustomGrid",
            fileHash,
          },
        },
      },
    };
  };
  const negativeEdit = analyzeTsxWriteback({
    relativeFile: "deck.tsx",
    sourceText,
    sourceMap: makeSourceMap(sourceText),
    document,
    patch: {
      schemaVersion: 1,
      id: "neg-1",
      baseRevision: document.provenance.revision,
      operations: [
        { type: "set-text", targetId: "n", text: "-7" },
        { type: "set-props", targetId: "r", props: { offset: -20 } },
      ],
    },
  });
  assert.equal(negativeEdit.supported, true, JSON.stringify(negativeEdit));
  assert.equal(negativeEdit.edits.length, 2);

  const adapter = {
    id: "custom-grid",
    version: 1,
    component: "CustomGrid",
    mapPatch: (_doc, patch) => ({
      invocationId: "grid",
      edits: [
        {
          kind: "array-item-field",
          prop: "items",
          itemId: "item-0",
          field: "foo-bar",
          current: patch.id === "p1" ? "before" : "after-1",
          next: patch.id === "p1" ? "after-1" : "after-2",
        },
      ],
    }),
  };
  const first = analyzeTsxWriteback({
    relativeFile: "deck.tsx",
    sourceText,
    sourceMap: makeSourceMap(sourceText),
    document,
    patternAdapters: [adapter],
    patch: {
      schemaVersion: 1,
      id: "p1",
      operations: [{ type: "set-text", targetId: "grid--item-0", text: "after-1" }],
    },
  });
  assert.equal(first.supported, true);
  const updatedSource = applyTsxTextEdits(sourceText, first.edits);
  assert.match(updatedSource, /"foo-bar": "after-1"/u);
  assert.doesNotMatch(updatedSource, /\["foo-bar"\]/u);

  const second = analyzeTsxWriteback({
    relativeFile: "deck.tsx",
    sourceText: updatedSource,
    sourceMap: makeSourceMap(updatedSource),
    document,
    patternAdapters: [adapter],
    patch: {
      schemaVersion: 1,
      id: "p2",
      operations: [{ type: "set-text", targetId: "grid--item-0", text: "after-2" }],
    },
  });
  assert.equal(second.supported, true);
});

test("translucent or rotated tables, charts, and connectors emit a single reveal animation on the group", async () => {
  const source = Deck({
    id: "reveal-deck",
    compatibility: "native",
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "slide",
      reveals: [["tbl"], ["ch"], ["conn"]],
      children: [
        Box({ id: "a", style: { position: "absolute", left: 20, top: 20, width: 60, height: 40 } }),
        Box({ id: "b", style: { position: "absolute", left: 160, top: 20, width: 60, height: 40 } }),
        Connector({
          id: "conn",
          from: { node: "a" },
          to: { node: "b" },
          label: "Link",
          style: { opacity: 0.6 },
        }),
        Table({
          id: "tbl",
          columns: [{ header: "K" }],
          rows: [["V"]],
          style: { position: "absolute", left: 20, top: 100, width: 140, height: 80, opacity: 0.7 },
        }),
        Chart({
          id: "ch",
          kind: "bar",
          categories: ["Q1"],
          series: [{ name: "S", values: [10] }],
          style: { position: "absolute", left: 200, top: 100, width: 220, height: 120, rotate: 5 },
        }),
      ],
    }),
  });
  const { deck } = compile(source, staticEngines);
  const { bytes } = await renderPptxBytes(deck);
  const zip = await JSZip.loadAsync(bytes);
  const slideXml = await zip.file("ppt/slides/slide1.xml").async("string");
  const targets = [...slideXml.matchAll(/<p:spTgt spid="(\d+)"\/>/gu)].map((match) => match[1]);
  assert.equal(targets.length, 3, `expected 3 reveal targets (one per grouped node), got ${targets.length}`);
  assert.equal(new Set(targets).size, 3);
});

test("serializeRawElement rejects cyclic props with an Error instead of RangeError stack overflow", () => {
  const cyclic = {};
  cyclic.self = cyclic;
  const element = Text({ id: "cyclic", style: cyclic, children: "Hi" });
  assert.throws(
    () => serializeRawElement(element),
    (error) => error instanceof Error && !(error instanceof RangeError) && /cycle/iu.test(error.message),
  );
});

test("inspectPptxZip accepts a valid ZIP whose comment contains PK\\x05\\x06", async () => {
  const zip = new JSZip();
  zip.file("hello.txt", "ok");
  const base = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  const comment = Buffer.from([0x41, 0x50, 0x4b, 0x05, 0x06, 0x42]);
  const withComment = Buffer.concat([base, comment]);
  // Update the 2-byte comment length at the original EOCD (base.length - 2).
  withComment.writeUInt16LE(comment.length, base.length - 2);
  assert.doesNotThrow(() => inspectPptxZip(withComment));
});

test("validateRegistry validates the repository registry/registry.json", async () => {
  const result = await validateRegistry(resolve(repoRoot, "registry/registry.json"));
  assert.equal(result.name, "pptx-ui-alpha");
  assert.ok(result.items >= 12);
});

test("DeckSourceLoader preserves relative JSX filenames when projectRoot traverses a symlink", async (t) => {
  const temp = await mkdtemp(join(tmpdir(), "pptx-ui-symlink-root-"));
  t.after(() => rm(temp, { recursive: true, force: true }));
  const realProject = join(temp, "real-project");
  const linkProject = join(temp, "link-project");
  await mkdir(join(realProject, "src"), { recursive: true });
  await symlink(realProject, linkProject);
  const deckPath = join(linkProject, "src", "deck.tsx");
  await writeFile(
    deckPath,
    `/** @jsxImportSource @pptx-ui/core */\nimport { Deck, Slide, Text } from "@pptx-ui/core/jsx";\nexport const deck = <Deck id="d"><Slide id="s"><Text id="t">Hi</Text></Slide></Deck>;\n`,
    "utf8",
  );
  const loader = new DeckSourceLoader();
  const root = await loader.load(deckPath, undefined, linkProject);
  assert.equal(root.source?.file, "src/deck.tsx");
});

test("readImageDimensions reads PNG, JPEG, GIF, and SVG dimensions without sharp", async () => {
  const pngBytes = await sharp({
    create: { width: 17, height: 9, channels: 4, background: { r: 20, g: 40, b: 60, alpha: 1 } },
  })
    .png()
    .toBuffer();
  const jpegBytes = await sharp({
    create: { width: 23, height: 13, channels: 3, background: { r: 20, g: 40, b: 60 } },
  })
    .jpeg()
    .toBuffer();
  const gifBytes = Buffer.from("GIF89a\x0b\x00\x07\x00\x00\x00\x00", "binary");
  assert.deepEqual(readImageDimensions(pngBytes, "image/png"), { width: 17, height: 9 });
  assert.deepEqual(readImageDimensions(jpegBytes, "image/jpeg"), { width: 23, height: 13 });
  assert.deepEqual(readImageDimensions(gifBytes, "image/gif"), { width: 11, height: 7 });
  assert.deepEqual(readImageDimensions(Buffer.from(svg), "image/svg+xml"), { width: 32, height: 32 });
  const prepared = await prepareImage(`data:image/png;base64,${pngBytes.toString("base64")}`, "native", "portable");
  assert.equal(prepared.width, 17);
  assert.equal(prepared.height, 9);
});

test("security escaping and validation stragglers are closed across PPTX, HTML, image-files, Tailwind, and export", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-sec-"));
  t.after(() => rm(dir, { recursive: true, force: true }));

  const doctypeSvg = `<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">${svg}`;
  await writeFile(join(dir, "doctype.svg"), doctypeSvg);
  assert.equal((await readImageFile(dir, "doctype.svg")).mediaType, "image/svg+xml");

  const entitySvg = `<!DOCTYPE svg [<!ENTITY xxe "bad">]>${svg}`;
  await writeFile(join(dir, "xxe.svg"), entitySvg);
  await assert.rejects(() => readImageFile(dir, "xxe.svg"), /do not match/u);

  const source = Deck({
    id: "escape-deck",
    metadata: { language: 'en-US" injected="1' },
    children: Slide({
      id: "slide",
      children: [
        Box({ id: "from", style: { position: "absolute", left: 10, top: 10, width: 40, height: 40 } }),
        Box({ id: "to", style: { position: "absolute", left: 120, top: 10, width: 40, height: 40 } }),
        Line({
          id: "evil-line",
          beginArrow: 'triangle" injected="1',
          style: { position: "absolute", left: 10, top: 70, width: 100, height: 2 },
        }),
        Connector({ id: "labeled-conn", from: { node: "from" }, to: { node: "to" }, label: "Flow" }),
        Table({
          id: "evil-table",
          borders: 'rows" onclick="alert(1)',
          columns: [{ header: "H", align: "left;background:red" }],
          rows: [["Cell"]],
          style: { width: 200, height: 80 },
        }),
        Chart({
          id: "evil-chart",
          kind: "pie",
          legendPos: 'b" onload="x',
          categories: ["A"],
          series: [{ name: "S", values: [1] }],
          style: { width: 200, height: 120 },
        }),
        Shape({
          id: "shadow-arc",
          kind: "arc",
          stroke: "176B68",
          strokeWidth: 3,
          style: {
            width: 80,
            height: 80,
            shadow: { color: "000000", opacity: 0.2, blur: 6, distance: 4, angle: 90 },
          },
        }),
      ],
    }),
  });
  const { deck } = compile(source, { ...staticEngines, lint: false });
  const { bytes } = await renderPptxBytes(deck);
  const zip = await JSZip.loadAsync(bytes);
  const slideXml = await zip.file("ppt/slides/slide1.xml").async("string");
  assert.doesNotMatch(slideXml, /injected="1"/u);

  const html = await renderHtmlDocument(deck, {});
  assert.doesNotMatch(html, /onclick=/u);
  assert.doesNotMatch(html, /onload=/u);
  assert.doesNotMatch(html, /background:red/u);

  const image = await renderSlideImage(deck, "slide", { scale: 1 });
  assert.ok(image.bytes.byteLength > 100);

  assert.throws(() => compileClassName("font-[]"), /Tailwind|utility/u);
  assert.throws(() => compileClassName("stroke-[-2]", undefined, { nodeType: "line" }), /Tailwind|utility/u);
  const transformed = transformTailwindTree(
    Deck({
      children: Slide({
        children: Shape({ id: "sh", className: "fill-card", fill: undefined }),
      }),
    }),
  );
  assert.ok(transformed.children[0].children[0].props.fill !== undefined);

  const compiled = await compilePresentation(
    Deck({ id: "null-opt", children: Slide({ id: "s", children: Text({ id: "t", children: "Ok" }) }) }),
    { layout: null, text: null, lint: false },
  );
  assert.equal(compiled.deck.id, "null-opt");
});
