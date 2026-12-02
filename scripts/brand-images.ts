// Renders the project icon set and the OpenGraph image from source.
// Run after `pnpm build`: node scripts/brand-images.ts
import { copyFile, mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { Canvas, loadImage, type CanvasRenderingContext2D, type Image } from "skia-canvas";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "@pptx-ui/node";
import { renderSlideImage } from "@pptx-ui/render-image";

const brand = "docs/images/brand";
const site = "website/public";
const iconSvg = `${brand}/icon.svg`;

await mkdir(brand, { recursive: true });
await copyFile(iconSvg, `${site}/favicon.svg`);
const icon = await loadImage(await readFile(iconSvg));

async function pngIcon(size: number, file: string): Promise<void> {
  const canvas = new Canvas(size, size);
  canvas.getContext("2d").drawImage(icon, 0, 0, size, size);
  await writeFile(file, await canvas.toBuffer("png"));
  console.log(file);
}
await pngIcon(180, `${site}/apple-touch-icon.png`);
await pngIcon(512, `${site}/icon-512.png`);
await pngIcon(512, `${brand}/icon.png`);

async function slide(source: string, slideId: string): Promise<Image> {
  const { deck, diagnostics } = await compilePresentation(await loadDeckModule(source), { text: "skia" });
  const problems = diagnostics.filter((diagnostic) => diagnostic.severity !== "info");
  if (problems.length > 0) throw new Error(`${source}: ${problems.map((p) => `${p.code} ${p.nodeId}`).join(", ")}`);
  const image = await renderSlideImage(deck, slideId, { scale: 1, cwd: dirname(source) });
  return loadImage(Buffer.from(image.bytes));
}

// OpenGraph: 1200 × 630, the size Twitter/X, LinkedIn, Slack and GitHub all crop well.
const width = 1200;
const height = 630;
const background = "#09090B";
const teal = "#2A9D90";
const sans = '"Helvetica Neue", Helvetica, Arial, sans-serif';
const mono = 'Menlo, "SF Mono", Consolas, monospace';

const canvas = new Canvas(width, height);
const ctx = canvas.getContext("2d");
ctx.fillStyle = background;
ctx.fillRect(0, 0, width, height);

// A soft teal glow behind the slides.
const glow = ctx.createRadialGradient(930, 330, 0, 930, 330, 520);
glow.addColorStop(0, "rgba(42, 157, 144, 0.30)");
glow.addColorStop(1, "rgba(42, 157, 144, 0)");
ctx.fillStyle = glow;
ctx.fillRect(0, 0, width, height);

function card(context: CanvasRenderingContext2D, image: Image, x: number, y: number, w: number, angle: number): void {
  const h = (w * 9) / 16;
  context.save();
  context.translate(x, y);
  context.rotate((angle * Math.PI) / 180);
  context.save();
  context.shadowColor = "rgba(0, 0, 0, 0.6)";
  context.shadowBlur = 50;
  context.shadowOffsetY = 24;
  context.beginPath();
  context.roundRect(-w / 2, -h / 2, w, h, 14);
  context.fillStyle = "#FFFFFF";
  context.fill();
  context.restore();
  context.beginPath();
  context.roundRect(-w / 2, -h / 2, w, h, 14);
  context.save();
  context.clip();
  context.drawImage(image, -w / 2, -h / 2, w, h);
  context.restore();
  context.strokeStyle = "rgba(255, 255, 255, 0.14)";
  context.lineWidth = 1.5;
  context.stroke();
  context.restore();
}

const [cover, charts, results] = await Promise.all([
  slide("examples/gallery/title-deck/deck.tsx", "title-deck--cover"),
  slide("examples/gallery/data-deck/deck.tsx", "data-deck--charts"),
  slide("examples/gallery/hero-deck/deck.tsx", "results"),
]);
card(ctx, cover, 1040, 150, 470, 8);
card(ctx, charts, 1075, 475, 470, -6);
card(ctx, results, 915, 322, 500, -2);

// Fade the slide stack into the text column.
const fade = ctx.createLinearGradient(520, 0, 640, 0);
fade.addColorStop(0, background);
fade.addColorStop(1, "rgba(9, 9, 11, 0)");
ctx.fillStyle = fade;
ctx.fillRect(0, 0, 640, height);
ctx.fillStyle = background;
ctx.fillRect(0, 0, 520, height);

const left = 80;
ctx.drawImage(icon, left, 96, 84, 84);
ctx.fillStyle = "#FAFAFA";
ctx.font = `bold 76px ${sans}`;
ctx.textBaseline = "alphabetic";
ctx.fillText("PPTX UI", left, 290);

ctx.font = `500 34px ${sans}`;
ctx.fillStyle = "#E4E4E7";
ctx.fillText("Write slides in React.", left, 360);
ctx.fillStyle = "#A1A1AA";
ctx.fillText("Get PowerPoint files", left, 404);
ctx.fillText("people can edit.", left, 448);

// The install command, as a pill.
const command = "npm install @pptx-ui/node";
ctx.font = `500 22px ${mono}`;
const pillWidth = ctx.measureText(command).width + 64;
ctx.beginPath();
ctx.roundRect(left, 494, pillWidth, 50, 25);
ctx.fillStyle = "#18181B";
ctx.fill();
ctx.strokeStyle = "#27272A";
ctx.lineWidth = 1.5;
ctx.stroke();
ctx.fillStyle = teal;
ctx.fillText("$", left + 22, 526);
ctx.fillStyle = "#E4E4E7";
ctx.fillText(command, left + 44, 526);

const og = await canvas.toBuffer("png");
await writeFile(`${brand}/og.png`, og);
await writeFile(`${site}/og.png`, og);
console.log(`${brand}/og.png`, `${Math.round(og.length / 1024)} KB`);
