// Renders the images used in the root README from their sources.
// Run after `pnpm build`: node scripts/readme-images.ts
import { mkdir, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { Canvas, loadImage, type CanvasRenderingContext2D, type Image } from "skia-canvas";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "@pptx-ui/node";
import { renderSlideImage } from "@pptx-ui/render-image";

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

// Single slides shown next to their source.
const shots: readonly [string, string | null, string][] = [
  ["examples/readme.tsx", null, "example"],
  ["examples/gallery/timeline-deck/deck.tsx", "timeline-deck--pipeline", "timeline-deck-pipeline"],
  ["examples/gallery/data-deck/deck.tsx", "data-deck--table", "data-deck-table"],
  ["examples/gallery/data-deck/deck.tsx", "data-deck--charts", "data-deck-charts"],
  ["examples/gallery/quote-deck/deck.tsx", "quote-deck--pull-two", "quote-deck-pull-two"],
];
for (const [source, slideId, name] of shots) {
  const bytes = await slideImage(source, slideId, 1.5);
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
