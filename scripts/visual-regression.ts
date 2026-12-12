#!/usr/bin/env node
// Visual regression for the example decks.
//
//   node scripts/visual-regression.ts            compare against tests/visual-baselines
//   node scripts/visual-regression.ts --update   approve the current renders as baselines
//
// Layout uses the shipped Yoga engine with the heuristic text measurer, so line
// breaks are identical on every machine, and every glyph is drawn from one
// bundled font. Anti-aliasing still differs by operating system, so the
// comparison is strict on the platform that recorded the baselines and
// tolerant of edge noise everywhere else. Failed slides write
// `actual.png` and `diff.png` under artifacts/visual-diff/.
import { createHash } from "node:crypto";
import { mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { basename, dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import sharp from "sharp";
import { FontLibrary } from "skia-canvas";
import { compilePresentation } from "pptx-ui";
import { loadDeckModule } from "@pptx-ui/cli";
import { renderSlideImage } from "@pptx-ui/mcp/render-image";
import type { LayoutDeck, LayoutNode } from "@pptx-ui/core";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
export const BASELINE_DIRECTORY = resolve(root, "tests", "visual-baselines");
const DIFF_DIRECTORY = resolve(root, "artifacts", "visual-diff");
const SCALE = 0.5;

// Draw every glyph from one bundled OFL font so macOS, Linux and Windows
// rasterize the same outlines. "Arial" also covers chart SVG labels.
const VISUAL_FACE = "PPTX UI Visual Inter";
const VISUAL_FONT = resolve(root, "tests", "fixtures", "fonts", "inter-latin-wght-normal.woff2");
FontLibrary.use(VISUAL_FACE, [VISUAL_FONT]);
FontLibrary.use("Arial", [VISUAL_FONT]);

function bundledFaces(deck: LayoutDeck): LayoutDeck {
  const copy = structuredClone(deck);
  const visit = (nodes: LayoutNode[]) => {
    for (const node of nodes) {
      if (node.text) node.text.fontFamilyUsed = VISUAL_FACE;
      visit(node.children);
    }
  };
  for (const slide of copy.slides) visit(slide.nodes);
  for (const key of Object.keys(copy.theme.fonts)) copy.theme.fonts[key] = VISUAL_FACE;
  return copy;
}

/** Deck entry files, relative to the repository root. */
export const VISUAL_DECKS: Readonly<Record<string, string>> = {
  "data-deck": "examples/gallery/data-deck/deck.tsx",
  "hero-deck": "examples/gallery/hero-deck/deck.tsx",
  "metrics-deck": "examples/gallery/metrics-deck/deck.tsx",
  "quote-deck": "examples/gallery/quote-deck/deck.tsx",
  "timeline-deck": "examples/gallery/timeline-deck/deck.tsx",
  "title-deck": "examples/gallery/title-deck/deck.tsx",
  "research-deck": "examples/research-deck/src/deck.tsx",
};

/**
 * Each check is "at most `ratio` of pixels may change by more than `delta`";
 * a comparison fails when any check fails.
 *
 * Same platform: renders are bit-identical, so even one changed letter fails.
 * Other platforms: glyphs come from the same bundled font but anti-aliasing
 * differs along edges. Edge noise is sparse; a moved block changes many pixels
 * by a lot, and a recolored region changes a large area by a little.
 */
const THRESHOLDS = {
  strict: [{ delta: 6, ratio: 0.0001 }],
  tolerant: [
    { delta: 72, ratio: 0.0025 },
    { delta: 12, ratio: 0.05 },
    { delta: 4, ratio: 0.15 },
  ],
} as const;

interface BaselineManifest {
  readonly format: "pptx-ui-visual-baselines/v1";
  readonly platform: NodeJS.Platform;
  readonly scale: number;
  readonly layout: "yoga";
  readonly text: "heuristic";
  readonly slides: Readonly<Record<string, readonly string[]>>;
}

export interface SlideComparison {
  readonly deck: string;
  readonly slideId: string;
  readonly mode: "strict" | "tolerant" | "missing-baseline" | "size-changed";
  readonly passed: boolean;
  readonly detail: string;
}

interface Raw {
  readonly data: Buffer;
  readonly width: number;
  readonly height: number;
}

async function raw(png: Uint8Array | Buffer, width?: number, height?: number): Promise<Raw> {
  let pipeline = sharp(png).ensureAlpha();
  if (width !== undefined && height !== undefined) pipeline = pipeline.resize(width, height, { kernel: "cubic" });
  const { data, info } = await pipeline.raw().toBuffer({ resolveWithObject: true });
  return { data, width: info.width, height: info.height };
}

function pixelCompare(expected: Raw, actual: Raw, threshold: number): { ratio: number; mask: Buffer } {
  // The mask marks pixels over `threshold` in red on a faded copy of `actual`.
  const mask = Buffer.alloc(expected.width * expected.height * 4);
  let changed = 0;
  for (let pixel = 0; pixel < expected.width * expected.height; pixel += 1) {
    const offset = pixel * 4;
    let delta = 0;
    for (let channel = 0; channel < 3; channel += 1) {
      delta = Math.max(delta, Math.abs((expected.data[offset + channel] ?? 0) - (actual.data[offset + channel] ?? 0)));
    }
    const gray = Math.round(
      ((actual.data[offset] ?? 0) + (actual.data[offset + 1] ?? 0) + (actual.data[offset + 2] ?? 0)) / 3,
    );
    if (delta > threshold) {
      changed += 1;
      mask.set([255, 0, 64, 255], offset);
    } else {
      mask.set([gray, gray, gray, 96], offset);
    }
  }
  return { ratio: changed / (expected.width * expected.height), mask };
}

export interface ImageComparison {
  readonly passed: boolean;
  readonly detail: string;
  /** Changed pixels in red over a faded copy of the render. */
  readonly diff?: Buffer;
}

/** Compare two PNGs of the same size, strictly (same platform) or tolerantly (cross-platform). */
export async function compareImages(
  expectedPng: Uint8Array | Buffer,
  actualPng: Uint8Array | Buffer,
  mode: "strict" | "tolerant",
): Promise<ImageComparison> {
  const expected = await raw(expectedPng);
  const actual = await raw(actualPng);
  if (expected.width !== actual.width || expected.height !== actual.height) {
    return { passed: false, detail: `${expected.width}×${expected.height} → ${actual.width}×${actual.height}` };
  }
  const checks = THRESHOLDS[mode].map((check) => ({
    delta: check.delta,
    limit: check.ratio,
    ...pixelCompare(expected, actual, check.delta),
  }));
  const failed = checks.find((check) => check.ratio > check.limit);
  const shown = failed ?? checks[0]!;
  return {
    passed: failed === undefined,
    detail: checks.map((check) => `${(check.ratio * 100).toFixed(3)}% >Δ${check.delta}`).join(", "),
    diff: await sharp(shown.mask, { raw: { width: actual.width, height: actual.height, channels: 4 } })
      .png()
      .toBuffer(),
  };
}

export async function renderDeckSlides(entry: string): Promise<Array<{ slideId: string; png: Uint8Array }>> {
  const element = await loadDeckModule(resolve(root, entry));
  const compiled = await compilePresentation(element, { layout: "yoga", text: "heuristic" });
  return renderLayoutSlides(compiled.deck, dirname(resolve(root, entry)));
}

/** Render every visible slide of a compiled deck with the bundled visual face. */
export async function renderLayoutSlides(
  layout: LayoutDeck,
  cwd = process.cwd(),
): Promise<Array<{ slideId: string; png: Uint8Array }>> {
  const deck = bundledFaces(layout);
  const images = [];
  for (const slide of deck.slides) {
    if (slide.hidden) continue;
    const image = await renderSlideImage(deck, slide.id, { scale: SCALE, cwd });
    images.push({ slideId: slide.id, png: image.bytes });
  }
  return images;
}

function baselinePath(deck: string, slideId: string): string {
  return join(BASELINE_DIRECTORY, deck, `${slideId.replace(/[^A-Za-z0-9_-]/gu, "_")}.png`);
}

async function readManifest(): Promise<BaselineManifest | undefined> {
  const text = await readFile(join(BASELINE_DIRECTORY, "manifest.json"), "utf8").catch(() => undefined);
  return text === undefined ? undefined : (JSON.parse(text) as BaselineManifest);
}

export async function updateBaselines(decks = VISUAL_DECKS): Promise<BaselineManifest> {
  await rm(BASELINE_DIRECTORY, { recursive: true, force: true });
  const slides: Record<string, string[]> = {};
  for (const [deck, entry] of Object.entries(decks)) {
    slides[deck] = [];
    for (const { slideId, png } of await renderDeckSlides(entry)) {
      const path = baselinePath(deck, slideId);
      await mkdir(dirname(path), { recursive: true });
      // Re-encode at maximum compression so baselines stay small in git.
      await writeFile(path, await sharp(png).png({ compressionLevel: 9, palette: false }).toBuffer());
      slides[deck].push(slideId);
    }
  }
  const manifest: BaselineManifest = {
    format: "pptx-ui-visual-baselines/v1",
    platform: process.platform,
    scale: SCALE,
    layout: "yoga",
    text: "heuristic",
    slides,
  };
  await writeFile(join(BASELINE_DIRECTORY, "manifest.json"), `${JSON.stringify(manifest, null, 2)}\n`, "utf8");
  return manifest;
}

// A reviewed platform render only applies to its exact canonical PNG. Updating
// that PNG invalidates the alternate automatically. Never relax a threshold.
export async function platformBaseline(
  path: string,
  canonical: Buffer,
  platform: NodeJS.Platform,
): Promise<Buffer | undefined> {
  const hash = createHash("sha256").update(canonical).digest("hex").slice(0, 12);
  const file = join(dirname(path), platform, basename(path, ".png") + "-" + hash + ".png");
  try {
    return await readFile(file);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return undefined;
    throw error;
  }
}

export async function compareBaselines(
  decks = VISUAL_DECKS,
  options: { strict?: boolean } = {},
): Promise<SlideComparison[]> {
  const manifest = await readManifest();
  if (!manifest) throw new Error("No visual baselines. Run `pnpm visual:update` to record them.");
  const strict =
    options.strict ?? (process.env.PPTX_UI_VISUAL_STRICT === "1" || manifest.platform === process.platform);
  await rm(DIFF_DIRECTORY, { recursive: true, force: true });
  const results: SlideComparison[] = [];
  for (const [deck, entry] of Object.entries(decks)) {
    const rendered = await renderDeckSlides(entry);
    const expectedIds = manifest.slides[deck] ?? [];
    const renderedIds = rendered.map((slide) => slide.slideId);
    for (const removed of expectedIds.filter((id) => !renderedIds.includes(id))) {
      results.push({
        deck,
        slideId: removed,
        mode: "missing-baseline",
        passed: false,
        detail: "slide no longer renders",
      });
    }
    for (const { slideId, png } of rendered) {
      const expectedPng = await readFile(baselinePath(deck, slideId)).catch(() => undefined);
      if (!expectedPng) {
        results.push({ deck, slideId, mode: "missing-baseline", passed: false, detail: "no approved baseline" });
        continue;
      }
      const alternate =
        manifest.platform === process.platform
          ? undefined
          : await platformBaseline(baselinePath(deck, slideId), expectedPng, process.platform);
      const mode = strict || alternate ? "strict" : "tolerant";
      const comparison = await compareImages(alternate ?? expectedPng, png, mode);
      const sizeChanged = comparison.detail.includes("→");
      const result: SlideComparison = {
        deck,
        slideId,
        mode: sizeChanged ? "size-changed" : mode,
        passed: comparison.passed,
        detail: comparison.detail,
      };
      if (!comparison.passed) {
        const directory = join(DIFF_DIRECTORY, deck, slideId);
        await mkdir(directory, { recursive: true });
        await writeFile(join(directory, "actual.png"), png);
        await writeFile(join(directory, "expected.png"), alternate ?? expectedPng);
        if (comparison.diff) await writeFile(join(directory, "diff.png"), comparison.diff);
      }
      results.push(result);
    }
  }
  return results;
}

if (import.meta.main) {
  if (process.argv.includes("--update")) {
    const manifest = await updateBaselines();
    const count = Object.values(manifest.slides).reduce((sum, ids) => sum + ids.length, 0);
    console.log(`Recorded ${count} baselines on ${manifest.platform} in ${BASELINE_DIRECTORY}.`);
  } else {
    const results = await compareBaselines(VISUAL_DECKS, process.argv.includes("--strict") ? { strict: true } : {});
    const failed = results.filter((result) => !result.passed);
    for (const result of results) {
      console.log(
        `${result.passed ? "ok  " : "FAIL"} ${result.deck}/${result.slideId} [${result.mode}] ${result.detail}`,
      );
    }
    if (failed.length > 0) {
      console.error(
        `\n${failed.length} slide(s) changed. Inspect artifacts/visual-diff/, then run \`pnpm visual:update\` if the change is intended.`,
      );
      process.exit(1);
    }
    console.log(`\n${results.length} slides match their baselines.`);
  }
}
