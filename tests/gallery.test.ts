import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import JSZip from "jszip";
import { templates } from "../examples/gallery/templates.ts";
import { installFromRegistry } from "@pptx-ui/cli/registry";
import { tmpdir } from "node:os";
import { mkdtemp, rm, readFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, "..");
const galleryRoot = join(repoRoot, "examples", "gallery");

const GALLERY_DECKS = [
  "quarterly-review",
  "title-deck",
  "metrics-deck",
  "timeline-deck",
  "quote-deck",
  "data-deck",
  "patterns-deck",
  ...templates.map(({ deck }) => deck),
];

async function readJson(path: string) {
  return JSON.parse(await readFile(path, "utf8"));
}

// The verify pipeline cleans the tree before running tests, so the gallery
// dist artifacts cannot be assumed to exist. Build them once per run; the
// script fails nonzero on any diagnostic, which this test treats as its own
// failure signal.
let built = false;
async function ensureGalleryBuilt() {
  if (built) return;
  execFileSync(process.execPath, [join(galleryRoot, "build.ts")], { cwd: repoRoot, stdio: "pipe" });
  built = true;
}
test("gallery build script compiles every deck with zero diagnostics and complete artifacts", async () => {
  await ensureGalleryBuilt();
  const dist = join(galleryRoot, "dist");
  for (const deckName of GALLERY_DECKS) {
    const deckDir = join(dist, deckName);
    const pptx = await readFile(join(deckDir, `${deckName}.pptx`));
    assert.ok(pptx.byteLength > 0, `${deckName}.pptx must be non-empty`);
    // PK zip magic
    assert.equal(pptx[0], 0x50, `${deckName}.pptx must be a ZIP container`);

    const slides = await readJson(join(deckDir, `${deckName}.slides.json`));
    assert.ok(Array.isArray(slides), `${deckName}.slides.json must be an array`);
    assert.ok(slides.length >= 2, `${deckName} must have at least 2 slides`);
    for (const slide of slides) {
      assert.equal(typeof slide.index, "number");
      assert.equal(typeof slide.html, "string");
      assert.ok(slide.html.length > 0, `slide ${slide.index} of ${deckName} must carry markup`);
    }

    const manifest = await readJson(join(deckDir, `${deckName}.manifest.json`));
    assert.ok(manifest && typeof manifest === "object");

    const html = await readFile(join(deckDir, `${deckName}.html`), "utf8");
    assert.ok(/class="slide"/u.test(html), `${deckName}.html must contain slide sections`);
  }
});

test("gallery decks exercise the headline primitives", async () => {
  const sources = await Promise.all(GALLERY_DECKS.map((name) => readFile(join(galleryRoot, name, "deck.tsx"), "utf8")));
  const all = sources.join("\n");

  assert.match(all, /<(Connector|Flowchart)\b/u, "timeline deck must draw connectors");
  assert.match(
    all,
    /kind:\s*"(area|doughnut|scatter)"|kind="(area|doughnut|scatter)"/u,
    "charts must include a wave-2 chart kind",
  );
  for (const source of sources) {
    assert.doesNotMatch(source, /\bany\b\s*:/iu, "no any annotations in showcase source");
    // Gallery decks show the one documented authoring import.
    assert.match(source, /from "pptx-ui";/u);
    assert.doesNotMatch(source, /@jsxImportSource|@pptx-ui\/core\/jsx/u);
  }
});

test("every gallery deck source assigns explicit stable ids", async () => {
  for (const deckName of GALLERY_DECKS) {
    const raw = await readFile(join(galleryRoot, deckName, "deck.tsx"), "utf8");
    const source = raw.replace(/\/\*[\s\S]*?\*\//gu, "").replace(/^\s*\/\/.*$/gmu, "");
    const elementCount = (source.match(/<(Deck|Slide|Text|Box|Shape|Line|Image|Table|Chart|Group|Connector)\b/gu) ?? [])
      .length;
    const idCount = (source.match(/\bid=(?:"|\{)/gu) ?? []).length;
    assert.ok(idCount >= elementCount, `${deckName}: every primitive needs an id (${idCount}/${elementCount})`);
  }
});

test("the CLI installs the gallery source and all eight layout patterns", async (t) => {
  const registry = join(repoRoot, "packages/cli/dist/registry/registry.json");
  const projectRoot = await mkdtemp(join(tmpdir(), "pptx-ui-templates-"));
  t.after(() => rm(projectRoot, { recursive: true, force: true }));
  const patterns = await installFromRegistry(registry, "slide-patterns", { projectRoot });
  assert.deepEqual(patterns.items, ["base-primitives", "slide-patterns"]);
  const file = await readFile(join(projectRoot, "components/presentation/patterns.tsx"), "utf8");
  assert.equal([...file.matchAll(/^export function \w+Slide\(/gmu)].length, 8);
  for (const { name, deck, slug } of templates) {
    await installFromRegistry(registry, name, { projectRoot });
    const source = await readFile(join(projectRoot, "templates", slug + ".tsx"), "utf8");
    assert.equal(source, await readFile(join(galleryRoot, deck, "deck.tsx"), "utf8"), name);
    assert.match(source, /export function [A-Z]\w*\(/u, name);
  }
});

test("template artwork, text, tables and charts remain native in every PowerPoint slide", async () => {
  await ensureGalleryBuilt();
  const dist = join(galleryRoot, "dist");
  const catalog = await readJson(join(dist, "templates.catalog.json"));
  assert.equal(templates.length, 10);
  assert.deepEqual(
    catalog.map((entry: { deck: string }) => entry.deck),
    templates.map((item) => item.deck),
  );
  for (const { deck, count, components } of catalog) {
    const base = join(dist, deck, deck);
    const manifest = await readJson(base + ".manifest.json");
    const zip = await JSZip.loadAsync(await readFile(base + ".pptx"));
    assert.ok(components.length > 0, deck);
    assert.ok(count >= 5, deck);
    assert.equal(manifest.slides.length, count, deck);
    assert.equal(zip.file(/^ppt\/slides\/slide\d+\.xml$/u).length, count, deck);
    assert.equal(zip.file(/^ppt\/media\//u).length, 0, deck);
    assert.deepEqual(manifest.convertedAssets, [], deck);
    let charts = 0;
    for (const [i, slide] of manifest.slides.entries()) {
      const xml = await zip.file(`ppt/slides/slide${i + 1}.xml`)!.async("string");
      const label = deck + "/" + slide.id;
      assert.ok(!xml.includes("<p:pic>"), label);
      assert.ok(xml.includes("<a:t>"), label);
      const names = new Set([...xml.matchAll(/<p:cNvPr\b[^>]*\bname="([^"]+)"/gu)].map((m) => m[1]));
      for (const node of slide.nodes) {
        if (["text", "shape", "table", "chart"].includes(node.type))
          assert.ok(names.has(node.id), label + " missing native " + node.id);
      }
      const expected = (type: string) => slide.nodes.filter((node: { type: string }) => node.type === type).length;
      assert.equal([...xml.matchAll(/<a:tbl[ >]/gu)].length, expected("table"), label);
      assert.equal([...xml.matchAll(/<c:chart[ >]/gu)].length, expected("chart"), label);
      charts += expected("chart");
    }
    assert.equal(zip.file(/^ppt\/charts\/chart\d+\.xml$/u).length, charts, deck);
    assert.equal(zip.file(/^ppt\/embeddings\/.*\.xlsx$/u).length, charts, deck);
  }
});
