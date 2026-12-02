// Copies compiled gallery artifacts (examples/gallery/dist/<deck>/<deck>.pptx)
// into website/public/gallery/<deck>/ so download links are static.
//
// Best-effort by design: when the gallery has not been compiled yet this script
// warns and exits 0 so dev servers and partial builds keep working.
import { cp, mkdir, readdir } from "node:fs/promises";
import { existsSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, "..", "..");
const distDir = join(repoRoot, "examples", "gallery", "dist");
const publicDir = join(repoRoot, "website", "public", "gallery");

if (!existsSync(distDir)) {
  console.warn(`[gallery] ${distDir} not found — run \`pnpm gallery\` first. Skipping .pptx copy.`);
  process.exit(0);
}

let entries;
try {
  entries = await readdir(distDir, { withFileTypes: true });
} catch (error) {
  console.warn(
    `[gallery] Could not read ${distDir}: ${error instanceof Error ? error.message : String(error)}. Skipping .pptx copy.`,
  );
  process.exit(0);
}

let copied = 0;
for (const entry of entries) {
  if (!entry.isDirectory()) continue;
  const deckDist = join(distDir, entry.name);
  const pptx = join(deckDist, `${entry.name}.pptx`);
  if (!existsSync(pptx)) {
    console.warn(`[gallery] No ${entry.name}.pptx in ${deckDist} — skipping this deck.`);
    continue;
  }
  const destination = join(publicDir, entry.name);
  await mkdir(destination, { recursive: true });
  await cp(pptx, join(destination, `${entry.name}.pptx`));
  if (entry.name === "quarterly-review") {
    await cp(join(deckDist, "quarterly-review-native.pptx"), join(destination, "quarterly-review-native.pptx"));
    copied += 1;
  }
  copied += 1;
}

console.log(`[gallery] Copied ${copied} .pptx artifact(s) into ${publicDir}`);
