// Renders the images used in the root README from their sources.
// Run after `pnpm build`: node scripts/readme-images.ts
import sharp from "sharp";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { Canvas, loadImage, type CanvasRenderingContext2D, type Image } from "skia-canvas";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "pptx-ui";
import { renderSlideImage } from "@pptx-ui/mcp/render-image";

const out = "docs/images/readme";
type LayoutDeck = Awaited<ReturnType<typeof compilePresentation>>["deck"];
const decks = new Map<string, LayoutDeck>();

async function slideImage(source: string, slideId: string | null, scale: number): Promise<Uint8Array> {
  let deck = decks.get(source);
  if (!deck) {
    const compiled = await compilePresentation(await loadDeckModule(source), { text: "skia" });
    const problems = compiled.diagnostics.filter((diagnostic) => diagnostic.severity !== "info");
    if (problems.length > 0) throw new Error(`${source}: ${problems.map((p) => `${p.code} ${p.nodeId}`).join(", ")}`);
    deck = compiled.deck;
    decks.set(source, deck);
  }
  const image = await renderSlideImage(deck, slideId ?? deck.slides[0]!.id, { scale, cwd: dirname(source) });
  return image.bytes;
}

await mkdir(out, { recursive: true });

// Single slides, framed with rounded corners and a hairline so they read as slides on
// GitHub's light and dark themes alike.
async function framed(bytes: Uint8Array): Promise<Buffer> {
  const image = await loadImage(Buffer.from(bytes));
  const inset = 2;
  const radius = 18;
  const canvas = new Canvas(image.width + inset * 2, image.height + inset * 2);
  const ctx = canvas.getContext("2d");
  ctx.save();
  ctx.beginPath();
  ctx.roundRect(inset, inset, image.width, image.height, radius);
  ctx.clip();
  ctx.drawImage(image, inset, inset);
  ctx.restore();
  ctx.beginPath();
  ctx.roundRect(inset - 0.5, inset - 0.5, image.width + 1, image.height + 1, radius);
  ctx.strokeStyle = "rgba(113, 113, 122, 0.45)";
  ctx.lineWidth = 1.5;
  ctx.stroke();
  return canvas.toBuffer("png");
}

const shots: readonly [string, string | null, string][] = [
  ["examples/readme.tsx", null, "example"],
  ["examples/gallery/data-deck/deck.tsx", "data-deck--table", "data-deck-table"],
  ["examples/gallery/timeline-deck/deck.tsx", "timeline-deck--pipeline", "timeline-deck-pipeline"],
  ["examples/gallery/data-deck/deck.tsx", "data-deck--charts", "data-deck-charts"],
  ["examples/gallery/metrics-deck/deck.tsx", "metrics-deck--quarterly", "metrics-deck-quarterly"],
  ["examples/gallery/quote-deck/deck.tsx", "quote-deck--pull-two", "quote-deck-pull-two"],
  ["examples/gallery/title-deck/deck.tsx", "title-deck--divider", "title-deck-divider"],
];
for (const [source, slideId, name] of shots) {
  const bytes = await framed(await slideImage(source, slideId, 1.5));
  await writeFile(`${out}/${name}.png`, bytes);
  console.log(`${out}/${name}.png`, `${Math.round(bytes.length / 1024)} KB`);
}

// The banner: a tilted wall of gallery slides on a dark field.
// Twelve different slides, three rows of four, each shown once.
const rows: readonly (readonly [deck: string, slide: string])[][] = [
  [
    ["data-deck", "data-deck--table"],
    ["title-deck", "title-deck--divider"],
    ["quote-deck", "quote-deck--pull-two"],
    ["metrics-deck", "metrics-deck--adoption"],
  ],
  [
    ["timeline-deck", "timeline-deck--pipeline"],
    ["title-deck", "title-deck--cover"],
    ["data-deck", "data-deck--charts"],
    ["quarterly-review", "overview"],
  ],
  [
    ["metrics-deck", "metrics-deck--quarterly"],
    ["quote-deck", "quote-deck--pull-one"],
    ["hero-deck", "results"],
    ["timeline-deck", "timeline-deck--sprint"],
  ],
];
const wall = rows.map((row) => row.map(([deck, slide]) => [`examples/gallery/${deck}/deck.tsx`, slide] as const));
const shown = wall.flat().map(([, slide]) => slide);
if (new Set(shown).size !== shown.length) throw new Error("The banner repeats a slide.");

const width = 2400;
const height = 960;
const tileW = 640;
const tileH = 360;
const spacing = 40;
const background = "#09090b";

const images = new Map<string, Image>();
for (const row of wall) {
  for (const [source, slideId] of row) {
    const key = `${source}#${slideId}`;
    if (!images.has(key)) images.set(key, await loadImage(Buffer.from(await slideImage(source, slideId, 1))));
  }
}

function roundedRect(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, r: number): void {
  ctx.beginPath();
  ctx.roundRect(x, y, w, h, r);
}

const canvas = new Canvas(width, height);
const ctx = canvas.getContext("2d");
ctx.fillStyle = background;
ctx.fillRect(0, 0, width, height);

ctx.save();
ctx.translate(width / 2, height / 2);
ctx.rotate((-10 * Math.PI) / 180);
const rowWidth = wall[0]!.length * tileW + (wall[0]!.length - 1) * spacing;
const wallHeight = wall.length * tileH + (wall.length - 1) * spacing;
wall.forEach((row, rowIndex) => {
  const offset = rowIndex % 2 === 0 ? -tileW / 4 : tileW / 4;
  row.forEach(([source, slideId], columnIndex) => {
    const x = -rowWidth / 2 + columnIndex * (tileW + spacing) + offset;
    const y = -wallHeight / 2 + rowIndex * (tileH + spacing);
    ctx.save();
    ctx.shadowColor = "rgba(0, 0, 0, 0.55)";
    ctx.shadowBlur = 36;
    ctx.shadowOffsetY = 18;
    roundedRect(ctx, x, y, tileW, tileH, 14);
    ctx.fillStyle = "#ffffff";
    ctx.fill();
    ctx.restore();
    ctx.save();
    roundedRect(ctx, x, y, tileW, tileH, 14);
    ctx.clip();
    ctx.drawImage(images.get(`${source}#${slideId}`)!, x, y, tileW, tileH);
    ctx.restore();
    roundedRect(ctx, x + 0.5, y + 0.5, tileW - 1, tileH - 1, 12);
    ctx.strokeStyle = "rgba(255, 255, 255, 0.12)";
    ctx.lineWidth = 2;
    ctx.stroke();
  });
});
ctx.restore();

// Fade the edges into the background so the wall reads as a window, not a crop.
const fade = (x0: number, y0: number, x1: number, y1: number): void => {
  const gradient = ctx.createLinearGradient(x0, y0, x1, y1);
  gradient.addColorStop(0, background);
  gradient.addColorStop(1, "rgba(9, 9, 11, 0)");
  ctx.fillStyle = gradient;
  ctx.fillRect(Math.min(x0, x1), Math.min(y0, y1), Math.abs(x1 - x0) || width, Math.abs(y1 - y0) || height);
};
fade(0, 0, 0, 180);
fade(0, height, 0, height - 180);
fade(0, 0, 260, 0);
fade(width, 0, width - 260, 0);

const vignette = ctx.createRadialGradient(width / 2, height / 2, height * 0.35, width / 2, height / 2, width * 0.62);
vignette.addColorStop(0, "rgba(9, 9, 11, 0)");
vignette.addColorStop(1, "rgba(9, 9, 11, 0.6)");
ctx.fillStyle = vignette;
ctx.fillRect(0, 0, width, height);

const banner = await canvas.toBuffer("png");
await writeFile(`${out}/banner.png`, banner);
console.log(`${out}/banner.png`, `${Math.round(banner.length / 1024)} KB`);

// The GitHub and npm cover uses the same slide renderer as the agent preview.
// Keep the title in the open center so the whole composition scales on mobile.
async function projectCover() {
  const cover = new Canvas(2160, 760);
  const pen = cover.getContext("2d");
  const halo = pen.createRadialGradient(1080, 320, 60, 1080, 380, 1050);
  halo.addColorStop(0, "#123837");
  halo.addColorStop(0.62, "#0a171e");
  halo.addColorStop(1, "#060912");
  pen.fillStyle = halo;
  pen.fillRect(0, 0, cover.width, cover.height);
  pen.fillStyle = "rgba(180, 244, 228, 0.16)";
  for (let x = 0; x < cover.width; x += 36) {
    for (let y = 0; y < cover.height; y += 36) {
      pen.beginPath();
      pen.arc(x, y, 1.6, 0, Math.PI * 2);
      pen.fill();
    }
  }
  async function tile(name: string, x: number, y: number, angle: number, w: number) {
    const bytes = await slideImage(`examples/gallery/${name}-deck/deck.tsx`, null, 1);
    const image = await loadImage(Buffer.from(bytes));
    const h = (w * 9) / 16;
    pen.save();
    pen.translate(x, y);
    pen.rotate((angle * Math.PI) / 180);
    pen.translate(-w / 2, -h / 2);
    pen.save();
    pen.shadowColor = "rgba(0,0,0,.6)";
    pen.shadowBlur = 54;
    pen.shadowOffsetY = 25;
    roundedRect(pen, 0, 0, w, h, 20);
    pen.fillStyle = "#000";
    pen.fill();
    pen.restore();
    roundedRect(pen, 0, 0, w, h, 20);
    pen.clip();
    pen.drawImage(image, 0, 0, w, h);
    pen.strokeStyle = "rgba(255,255,255,.34)";
    pen.lineWidth = 3;
    pen.stroke();
    pen.restore();
  }
  await tile("research", 235, 10, -10, 554);
  await tile("studio", 195, 744, 8, 610);
  await tile("swiss", 306, 366, -7, 588);
  await tile("venture", 1922, 20, 9, 592);
  await tile("japanese", 1908, 778, -7, 606);
  await tile("editorial", 1852, 379, 7, 624);
  const icon = await loadImage("docs/images/brand/icon.png");
  pen.drawImage(icon, 980, 135, 200, 200);
  pen.font = 'bold 182px "Helvetica Neue", Arial, sans-serif';
  pen.textAlign = "center";
  pen.fillStyle = "#fff";
  pen.fillText("PPTX UI", 1080, 532);
  await writeFile(`${out}/cover.png`, await cover.toBuffer("png"));
}

await projectCover();
for (const [name, id] of [
  ["swiss", "sequence"],
  ["studio", "offbeat"],
  ["editorial", "next"],
  ["midnight", "peak"],
] as const) {
  const bytes = await slideImage(`examples/gallery/${name}-deck/deck.tsx`, id, 1);
  await writeFile(`${out}/${name}.png`, await framed(bytes));
}

// Compile the actual sample at each value so the preview tracks the chart renderer.
async function chartDemo() {
  const source = await readFile("examples/readme.tsx", "utf8");
  const literal = /const rides = (\[[\d, ]+\]);/u.exec(source)?.[1];
  if (!literal) throw new Error("Expected the README rides array");
  const rides: number[] = JSON.parse(literal);
  // Saturday and Sunday peak in the same 150–200 interval, keeping the axis fixed.
  const steps = 36;
  const directory = await mkdtemp("examples/.readme-");
  const frames: Buffer[] = [];
  const width = 960;
  const height = 620;
  try {
    for (let i = 0; i <= steps; i++) {
      const values = [...rides];
      values[6] = Math.round(rides[6]! + 40 * (1 - Math.cos((Math.PI * i) / steps)));
      const file = `${directory}/frame-${i}.tsx`;
      const data = `[${values.join(", ")}]`;
      await writeFile(file, source.replace(literal, data));
      const image = await loadImage(Buffer.from(await slideImage(file, "bridge", 1)));
      const frame = new Canvas(width, height);
      const ctx = frame.getContext("2d");
      ctx.drawImage(image, 0, 0);
      ctx.fillStyle = "#19132b";
      ctx.fillRect(0, 540, width, 80);
      ctx.font = "bold 27px Menlo, monospace";
      ctx.fillStyle = "#c6b6ff";
      ctx.fillText("const rides = ", 48, 589);
      ctx.fillStyle = "#fff";
      ctx.fillText(data, 48 + ctx.measureText("const rides = ").width, 589);
      frames.push(
        await sharp(await frame.toBuffer("png"))
          .removeAlpha()
          .raw()
          .toBuffer(),
      );
    }
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
  const sequence = [...frames, ...frames.slice(1, -1).reverse()];
  await sharp(Buffer.concat(sequence), {
    raw: { width, height: height * sequence.length, channels: 3, pageHeight: height },
  })
    .gif({ delay: sequence.map((_, i) => (i % steps === 0 ? 1500 : 40)), loop: 0, dither: 0 })
    .toFile(`${out}/rides.gif`);
}
await chartDemo();
