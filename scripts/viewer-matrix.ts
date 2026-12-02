#!/usr/bin/env node
// Collect native viewer observations, including unavailable viewers, in one report.
import { copyFile, mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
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
} from "../tests/helpers/viewer-probes.ts";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const viewersDirectory = resolve(root, "artifacts", "viewers");
const workDirectory = await mkdtemp(join(tmpdir(), "pptx-ui-viewer-matrix-"));
const pptxPath = join(workDirectory, "viewer-fixture.pptx");
const pdfPath = join(workDirectory, "viewer-fixture.pdf");

await mkdir(viewersDirectory, { recursive: true });

const rendered = await renderViewerFixture(pptxPath);
console.log(`Rendered fixture deck (${rendered.compile.stats.slideCount} slide) -> ${pptxPath}`);

const report = await buildViewerMatrixReport([
  keynoteProbe(pptxPath, pdfPath),
  powerpointProbeRecord(pptxPath, join(workDirectory, "powerpoint.pdf")),
  libreofficeProbeRecord(pptxPath, join(workDirectory, "libreoffice")),
  Promise.resolve(googleSlidesProbeRecord()),
]);

await copyFile(pptxPath, join(viewersDirectory, "fixture.pptx"));
for (const entry of report.targets) {
  const output = join(viewersDirectory, `${entry.target}.pdf`);
  if (entry.status === "verified") {
    const pdf =
      entry.target === "keynote-macos"
        ? pdfPath
        : entry.target === "libreoffice"
          ? join(workDirectory, "libreoffice", "viewer-fixture.pdf")
          : join(workDirectory, "powerpoint.pdf");
    await copyFile(pdf, output);
  } else {
    await rm(output, { force: true });
  }
  await writeFile(join(viewersDirectory, `${entry.target}.json`), `${JSON.stringify(entry, null, 2)}\n`);
}
await rm(workDirectory, { recursive: true, force: true });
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

const required = process.argv
  .slice(2)
  .find((arg) => arg.startsWith("--require="))
  ?.slice("--require=".length);
if (required && !report.targets.some((entry) => entry.target === required && entry.status === "verified")) {
  throw new Error(`Missing successful PDF export from ${required}. See artifacts/viewers/report.json.`);
}
