// Gallery snapshot builder: compiles every examples/gallery/<deck>/deck.tsx and
// writes per-deck artifacts into examples/gallery/dist/<deck>/ :
//   <deck>.pptx, <deck>.html, <deck>.slides.json, <deck>.manifest.json
// Fails nonzero if ANY deck produces an error or warning diagnostic.
import { mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { templates } from "./templates.ts";
import { revealFrames } from "@pptx-ui/core";
import { loadDeckModule } from "@pptx-ui/cli";
import { renderPptx } from "pptx-ui/render-pptx";
import { renderPresentation } from "pptx-ui/node";

const here = dirname(fileURLToPath(import.meta.url));
const decks = [
  "showcase",
  "quarterly-review",
  "hero-deck",
  "title-deck",
  "metrics-deck",
  "timeline-deck",
  "quote-deck",
  "data-deck",
  "patterns-deck",
  ...templates.map((t) => t.deck),
];

/**
 * Extract each slide's inner-canvas markup from the compiled HTML document the
 * way renderHtml emits it: one `<section class="slide-card..." id="preview-...">`
 * per slide whose `.slide-frame` wraps exactly one root `<div class="slide" ...>`
 * element. Returns that element's full outerHTML in slide order.
 */
function extractSlideHtml(html: string) {
  const slides = [];
  const sectionPattern = /<section class="slide-card[^"]*"[^>]*>[\s\S]*?<\/section>/gu;
  for (const match of html.matchAll(sectionPattern)) {
    const section = match[0];
    const start = section.indexOf('<div class="slide"');
    if (start === -1) continue;
    // Walk forward tracking div nesting to find this element's closing tag.
    const tagPattern = /<\/?div\b[^>]*>/gu;
    tagPattern.lastIndex = start;
    let depth = 0;
    let end = -1;
    for (let m = tagPattern.exec(section); m !== null; m = tagPattern.exec(section)) {
      if (m[0].startsWith("</")) {
        depth -= 1;
        if (depth === 0) {
          end = m.index + m[0].length;
          break;
        }
      } else if (!m[0].endsWith("/>")) {
        depth += 1;
      }
    }
    if (end !== -1) slides.push(section.slice(start, end));
  }
  return slides;
}

let failed = false;
const catalog = [];

for (const deck of decks) {
  const outDir = resolve(here, "dist", deck);
  await rm(outDir, { recursive: true, force: true });
  await mkdir(outDir, { recursive: true });

  const showcase = deck === "showcase";
  const directory = showcase ? resolve(here, "../research-deck") : join(here, deck);
  const element = await loadDeckModule(join(directory, showcase ? "src/deck.tsx" : "deck.tsx"));
  const result = await renderPresentation(element, {
    outputPath: join(outDir, `${deck}.pptx`),
    previewPath: join(outDir, `${deck}.html`),
    diagnosticsPath: false,
    cwd: showcase ? directory : resolve(here, ".."),
    text: "skia",
    strict: false,
    writeManifest: true,
  });

  if (deck === "quarterly-review") {
    await renderPptx(
      { ...result.compile.deck, compatibility: "native" },
      {
        outputPath: join(outDir, "quarterly-review-native.pptx"),
        writeManifest: false,
      },
    );
  }

  const errors = result.compile.diagnostics.filter((d) => d.severity === "error");
  const warnings = result.compile.diagnostics.filter((d) => d.severity === "warning");

  const html = await readFile(join(outDir, `${deck}.html`), "utf8");
  const slides = extractSlideHtml(html);
  await writeFile(
    join(outDir, `${deck}.slides.json`),
    `${JSON.stringify(
      slides.map((html2, index) => ({ index, html: html2 })),
      null,
      2,
    )}\n`,
    "utf8",
  );

  const template = templates.find((entry) => entry.deck === deck);
  if (template) {
    const components = [
      ...(await readFile(join(directory, "deck.tsx"), "utf8")).matchAll(/^export function ([A-Z]\w*)\(/gmu),
    ].map((match) => match[1]!);
    catalog.push({ ...template, components, count: slides.length, cover: slides[0] });
  }
  const stats = result.compile.stats;
  const ok =
    errors.length === 0 &&
    warnings.length === 0 &&
    stats.overflowCount === 0 &&
    slides.length === revealFrames(result.compile.deck).slides.length;
  console.log(
    `${ok ? "OK  " : "FAIL"} ${deck}: ${stats.slideCount} slides / ${stats.nodeCount} nodes in ${stats.durationMs.toFixed(1)}ms — ` +
      `${errors.length} errors, ${warnings.length} warnings, ${stats.overflowCount} overflows, ${slides.length} snapshots`,
  );
  for (const diagnostic of [...errors, ...warnings]) {
    console.log(`       ${diagnostic.severity} ${diagnostic.code}: ${diagnostic.message}`);
  }
  if (!ok) failed = true;
}

if (failed) process.exitCode = 1;
else await writeFile(join(here, "dist/templates.catalog.json"), JSON.stringify(catalog) + "\n");
