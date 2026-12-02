import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { renderPresentation } from "@pptx-ui/node";
import { deck } from "./dist/deck.js";

const here = dirname(fileURLToPath(import.meta.url));
const base = resolve(here, "../../artifacts/pptx-ui-alpha-showcase");
const result = await renderPresentation(deck, {
  outputPath: `${base}.pptx`,
  previewPath: `${base}.html`,
  diagnosticsPath: `${base}.diagnostics.json`,
  cwd: here,
  text: "skia",
  strict: false,
  writeManifest: true,
});

const errors = result.compile.diagnostics.filter((diagnostic) => diagnostic.severity === "error");
const warnings = result.compile.diagnostics.filter((diagnostic) => diagnostic.severity === "warning");
console.log(
  `Built ${result.compile.stats.slideCount} slides / ${result.compile.stats.nodeCount} nodes in ${result.compile.stats.durationMs.toFixed(1)}ms.`,
);
console.log(
  `${errors.length} errors; ${warnings.length} warnings; ${result.compile.stats.overflowCount} overflows; ${result.pptx.convertedAssets.length} converted assets.`,
);
if (errors.length > 0) process.exitCode = 1;
