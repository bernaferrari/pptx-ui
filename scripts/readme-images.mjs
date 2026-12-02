// Renders the slide images used in the root README from the gallery sources.
// Run after `pnpm build`: node scripts/readme-images.mjs
import { mkdir, writeFile } from "node:fs/promises";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "@pptx-ui/node";
import { renderSlideImage } from "@pptx-ui/render-image";

const shots = [
  ["hero-deck", "results"],
  ["data-deck", "data-deck--table"],
  ["timeline-deck", "timeline-deck--pipeline"],
  ["quote-deck", "quote-deck--pull-two"],
  ["data-deck", "data-deck--charts"],
  ["title-deck", null],
];

await mkdir("docs/images/readme", { recursive: true });
for (const [name, slideId] of shots) {
  const cwd = `examples/gallery/${name}`;
  const { deck, diagnostics } = await compilePresentation(await loadDeckModule(`${cwd}/deck.tsx`), { text: "skia" });
  const problems = diagnostics.filter((diagnostic) => diagnostic.severity !== "info");
  if (problems.length > 0) throw new Error(`${name}: ${problems.map((p) => `${p.code} ${p.nodeId}`).join(", ")}`);
  const id = slideId ?? deck.slides[0].id;
  const image = await renderSlideImage(deck, id, { scale: 1.5, cwd });
  const file = `docs/images/readme/${name}-${id.split("--").pop()}.png`;
  await writeFile(file, image.bytes);
  console.log(file, `${Math.round(image.bytes.length / 1024)} KB`);
}
