// Renders the slide images used in the root README from their sources.
// Run after `pnpm build`: node scripts/readme-images.ts
import { mkdir, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "@pptx-ui/node";
import { renderSlideImage } from "@pptx-ui/render-image";

const shots: readonly [string, string | null, string][] = [
  ["examples/readme.tsx", null, "example"],
  ["examples/gallery/timeline-deck/deck.tsx", "timeline-deck--pipeline", "timeline-deck-pipeline"],
  ["examples/gallery/data-deck/deck.tsx", "data-deck--table", "data-deck-table"],
];

await mkdir("docs/images/readme", { recursive: true });
for (const [source, slideId, name] of shots) {
  const { deck, diagnostics } = await compilePresentation(await loadDeckModule(source), { text: "skia" });
  const problems = diagnostics.filter((diagnostic) => diagnostic.severity !== "info");
  if (problems.length > 0) throw new Error(`${source}: ${problems.map((p) => `${p.code} ${p.nodeId}`).join(", ")}`);
  const image = await renderSlideImage(deck, slideId ?? deck.slides[0]!.id, { scale: 1.5, cwd: dirname(source) });
  const file = `docs/images/readme/${name}.png`;
  await writeFile(file, image.bytes);
  console.log(file, `${Math.round(image.bytes.length / 1024)} KB`);
}
