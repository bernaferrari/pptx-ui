import { execFile } from "node:child_process";
import { mkdir, readFile, readdir, rm } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";
import sharp from "sharp";
import { compile } from "@pptx-ui/core";
import { StaticLayoutEngine } from "@pptx-ui/layout";
import { renderHtml } from "@pptx-ui/render-html";
import { renderPptx } from "@pptx-ui/render-pptx";
import { HeuristicTextMeasurer } from "@pptx-ui/text";
import { rendererConformanceFixture } from "../tests/fixtures/renderer-conformance.mjs";

const run = promisify(execFile);
const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const artifacts = resolve(root, "artifacts");
const pptx = resolve(artifacts, "pptx-ui-alpha-showcase.pptx");
const diagnosticsPath = resolve(artifacts, "pptx-ui-alpha-showcase.diagnostics.json");
const manifestPath = resolve(artifacts, "pptx-ui-alpha-showcase.manifest.json");
const renderDirectory = resolve(artifacts, "render");

const diagnostics: { diagnostics: import("@pptx-ui/core").Diagnostic[]; stats: { overflowCount: number } } = JSON.parse(
  await readFile(diagnosticsPath, "utf8"),
);
const errors = diagnostics.diagnostics.filter((entry) => entry.severity === "error");
const warnings = diagnostics.diagnostics.filter((entry) => entry.severity === "warning");
if (errors.length > 0 || warnings.length > 0 || diagnostics.stats.overflowCount > 0) {
  throw new Error(
    `Visual verification requires a clean build; found ${errors.length} errors, ${warnings.length} warnings and ${diagnostics.stats.overflowCount} overflows.`,
  );
}

const manifest = JSON.parse(await readFile(manifestPath, "utf8"));
if (manifest.convertedAssets.length !== 1 || manifest.convertedAssets[0].mediaType !== "image/png") {
  throw new Error("Expected one SVG-to-PNG compatibility conversion in the showcase manifest.");
}

await run("unzip", ["-t", pptx]);
const { stdout: packageEntries } = await run("unzip", ["-Z1", pptx]);
const media = packageEntries.split(/\r?\n/u).filter((entry) => entry.startsWith("ppt/media/") && !entry.endsWith("/"));
if (media.length === 0) throw new Error("The showcase PPTX contains no media assets.");
if (media.some((entry) => /\.(svg|webp|avif)$/iu.test(entry))) {
  throw new Error(`Portable PPTX contains unsafe media: ${media.join(", ")}`);
}

await rm(renderDirectory, { recursive: true, force: true });
await mkdir(renderDirectory, { recursive: true });
const writerProfile = `-env:UserInstallation=${pathToFileURL(resolve(renderDirectory, "viewer-profile")).href}`;
await run("soffice", [writerProfile, "--headless", "--convert-to", "pdf", "--outdir", renderDirectory, pptx]);
const pdf = resolve(renderDirectory, "pptx-ui-alpha-showcase.pdf");
await run("pdftoppm", ["-png", "-r", "120", pdf, resolve(renderDirectory, "slide")]);
const slides = (await readdir(renderDirectory))
  .filter((entry) => /^slide-\d+\.png$/u.test(entry))
  .sort((a, b) => Number(a.match(/\d+/u)?.[0]) - Number(b.match(/\d+/u)?.[0]))
  .map((entry) => resolve(renderDirectory, entry));
const expectedSlides = manifest.slides.length;
if (slides.length !== expectedSlides) {
  throw new Error(`Expected ${expectedSlides} rendered slides from the manifest; found ${slides.length}.`);
}
const thumbnailWidth = 480;
const gutter = 14;
const columns = 2;
async function assertPainted(path: string): Promise<void> {
  const { channels } = await sharp(path).stats();
  if (channels.slice(0, 3).every(({ min, max }) => max - min < 12))
    throw new Error(`Viewer rendered a blank or nearly uniform image: ${path}.`);
}
await Promise.all(slides.map(assertPainted));

const thumbnails = await Promise.all(
  slides.map((slide) =>
    sharp(slide)
      .resize({ width: thumbnailWidth, withoutEnlargement: true })
      .png()
      .toBuffer({ resolveWithObject: true }),
  ),
);
const thumbnailHeight = Math.max(...thumbnails.map(({ info }) => info.height));
const rows = Math.ceil(thumbnails.length / columns);
const montageWidth = gutter + columns * (thumbnailWidth + gutter);
const montageHeight = gutter + rows * (thumbnailHeight + gutter);
await sharp({
  create: {
    width: montageWidth,
    height: montageHeight,
    channels: 3,
    background: "#0B1119",
  },
})
  .composite(
    thumbnails.map(({ data, info }, index) => ({
      input: data,
      left: gutter + (index % columns) * (thumbnailWidth + gutter) + Math.floor((thumbnailWidth - info.width) / 2),
      top:
        gutter +
        Math.floor(index / columns) * (thumbnailHeight + gutter) +
        Math.floor((thumbnailHeight - info.height) / 2),
    })),
  )
  .png()
  .toFile(resolve(renderDirectory, "montage.png"));

const conformance = compile(rendererConformanceFixture(), {
  layoutEngine: new StaticLayoutEngine(),
  textMeasurer: new HeuristicTextMeasurer(),
  strict: true,
  lint: false,
});
const conformancePptx = resolve(renderDirectory, "renderer-conformance.pptx");
const conformanceHtml = resolve(renderDirectory, "renderer-conformance.html");
await renderPptx(conformance.deck, { outputPath: conformancePptx, writeManifest: true });
await renderHtml(conformance.deck, { outputPath: conformanceHtml, diagnostics: conformance.diagnostics });
await run("soffice", [
  writerProfile,
  "--headless",
  "--convert-to",
  "pdf",
  "--outdir",
  renderDirectory,
  conformancePptx,
]);
const conformancePdf = resolve(renderDirectory, "renderer-conformance.pdf");
await run("pdftoppm", [
  "-png",
  "-r",
  "120",
  "-f",
  "1",
  "-l",
  "1",
  "-singlefile",
  conformancePdf,
  resolve(renderDirectory, "renderer-conformance"),
]);
await assertPainted(resolve(renderDirectory, "renderer-conformance.png"));

console.log(
  `Verified PPTX package, rendered ${slides.length} showcase slides, and wrote the renderer-conformance HTML/PPTX/PDF/PNG artifacts to ${renderDirectory}.`,
);
