// Render the actual PowerPoint packages, then build a contact sheet for each
// template and a cover sheet for comparing the entire collection.
import { execFile } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm } from "node:fs/promises";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";
import sharp from "sharp";
import { templates } from "../examples/gallery/templates.ts";

const run = promisify(execFile);
const root = resolve(import.meta.dirname, "..");
const dist = join(root, "examples/gallery/dist");
const output = join(root, "artifacts/templates");
await mkdir(output, { recursive: true });
const temp = await mkdtemp(join(output, ".proof-"));
const width = 480;
const height = 270;
const gap = 12;
async function sheet(images: Buffer[], name: string) {
  const rows = Math.ceil(images.length / 2);
  const canvas = sharp({
    create: { width: 2 * width + gap * 3, height: rows * (height + gap) + gap, channels: 3, background: "#ebeae7" },
  });
  await canvas
    .composite(
      images.map((input, i) => ({
        input,
        left: gap + (i % 2) * (width + gap),
        top: gap + Math.floor(i / 2) * (height + gap),
      })),
    )
    .png()
    .toFile(join(output, name + ".png"));
}

try {
  const profile = "-env:UserInstallation=" + pathToFileURL(join(temp, "profile")).href;
  await run(
    "soffice",
    [
      profile,
      "--headless",
      "--convert-to",
      "pdf",
      "--outdir",
      temp,
      ...templates.map(({ deck }) => join(dist, deck, deck + ".pptx")),
    ],
    { timeout: 180000 },
  );
  const covers: Buffer[] = [];
  for (const { deck, slug } of templates) {
    const pdf = join(temp, deck + ".pdf");
    const manifest = JSON.parse(await readFile(join(dist, deck, deck + ".manifest.json"), "utf8"));
    const { stdout } = await run("pdfinfo", [pdf], { env: { ...process.env, LC_ALL: "C" } });
    const pages = Number(/^Pages:\s+(\d+)/mu.exec(stdout)?.[1]);
    if (pages !== manifest.slides.length)
      throw new Error(`${deck} exported ${pages} pages, expected ${manifest.slides.length}.`);
    const images: Buffer[] = [];
    await run("pdftoppm", ["-scale-to", String(width), "-png", pdf, join(temp, slug)], { timeout: 60000 });
    for (let i = 1; i <= pages; i++) {
      const image = await readFile(join(temp, slug + "-" + String(i).padStart(String(pages).length, "0") + ".png"));
      const stats = await sharp(image).stats();
      if (stats.channels.slice(0, 3).every((c) => c.max - c.min < 12))
        throw new Error(`${deck} page ${i} looks blank.`);
      images.push(image);
    }
    covers.push(images[0]!);
    await sheet(images, slug);
    console.log(`${deck} · ${pages} pages`);
  }
  await sheet(covers, "collection");
} finally {
  await rm(temp, { recursive: true, force: true });
}
