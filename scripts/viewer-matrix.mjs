#!/usr/bin/env node
/**
 * Proprietary-viewer validation harness.
 *
 * Renders the shared viewer-matrix fixture deck, probes each proprietary
 * viewer honestly (Keynote for real via AppleScript; PowerPoint, LibreOffice,
 * and Google Slides recorded at their true availability), and writes
 * machine-readable evidence under artifacts/viewers/.
 *
 * Always exits 0: this is an evidence runner, not a gate. Read the summary
 * table and artifacts/viewers/report.json to see what actually ran.
 */
import { mkdir, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import {
  buildViewerMatrixReport,
  googleSlidesProbeRecord,
  keynoteProbe,
  libreofficeProbeRecord,
  powerpointProbeRecord,
  renderViewerFixture,
} from "../tests/helpers/viewer-probes.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const viewersDirectory = resolve(root, "artifacts", "viewers");
const workDirectory = join(tmpdir(), `pptx-ui-viewer-matrix-${process.pid}`);
const pptxPath = join(workDirectory, "viewer-fixture.pptx");
const pdfPath = join(workDirectory, "viewer-fixture.pdf");

await mkdir(workDirectory, { recursive: true });
await mkdir(viewersDirectory, { recursive: true });

const rendered = await renderViewerFixture(pptxPath);
console.log(`Rendered fixture deck (${rendered.compile.stats.slideCount} slide) -> ${pptxPath}`);

const report = await buildViewerMatrixReport([
  keynoteProbe(pptxPath, pdfPath),
  Promise.resolve(powerpointProbeRecord()),
  Promise.resolve(libreofficeProbeRecord()),
  Promise.resolve(googleSlidesProbeRecord()),
]);

for (const entry of report.targets.filter((item) => item.target === "keynote-macos" && item.status === "verified")) {
  await writeFile(
    join(viewersDirectory, "keynote-macos.json"),
    `${JSON.stringify(entry, null, 2)}\n`,
    "utf8",
  );
}
await writeFile(join(viewersDirectory, "report.json"), `${JSON.stringify(report, null, 2)}\n`, "utf8");

const targetWidth = Math.max(...report.targets.map((entry) => entry.target.length));
const statusWidth = Math.max(...report.targets.map((entry) => entry.status.length));
console.log("");
console.log("Viewer matrix summary");
console.log("-".repeat(targetWidth + statusWidth + 5));
for (const entry of report.targets) {
  const detail = entry.detail ? ` — ${entry.detail}` : "";
  console.log(`${entry.target.padEnd(targetWidth)}  ${entry.status.padEnd(statusWidth)}${detail}`);
}
console.log("");
console.log(`Evidence written to ${join(viewersDirectory, "report.json")}`);
