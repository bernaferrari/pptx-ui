#!/usr/bin/env node
// Compare layout line breaks with the lines a viewer drew in its PDF export.
//
//   node scripts/line-break-drift.ts --layout dist/deck.layout.json --pdf powerpoint.pdf \
//     --viewer powerpoint-windows [--out drift.json] [--max-drift 0.1]
//
// The layout file is the `.layout.json` sidecar `pptx-ui build` writes. The PDF
// can come from any viewer: PowerPoint, Keynote, LibreOffice or a Google Slides
// download. Text is read with Poppler's `pdftotext -bbox-layout`.
import { execFile } from "node:child_process";
import { readFile, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { promisify } from "node:util";
import { parseArgs } from "node:util";
import {
  measureLineBreakDrift,
  parsePdfTextLayout,
  type LayoutSnapshot,
  type LineBreakDriftReport,
} from "@pptx-ui/core";

const run = promisify(execFile);

export async function lineBreakDriftFromPdf(
  snapshot: LayoutSnapshot,
  pdfPath: string,
  viewer: string,
): Promise<LineBreakDriftReport> {
  let xhtml: string;
  try {
    ({ stdout: xhtml } = await run("pdftotext", ["-bbox-layout", pdfPath, "-"], { maxBuffer: 64 * 1024 * 1024 }));
  } catch (error) {
    throw new Error("pdftotext (Poppler) is required to read viewer PDFs. Install poppler-utils.", { cause: error });
  }
  return measureLineBreakDrift(snapshot, parsePdfTextLayout(xhtml), { viewer });
}

export function formatDriftSummary(report: LineBreakDriftReport): string {
  const { summary } = report;
  const percent = (summary.driftRate * 100).toFixed(1);
  const lines = [
    `${report.viewer}: ${summary.exact}/${summary.compared} text nodes break exactly as laid out (${percent}% drift).`,
    `  same line count, different breaks: ${summary.sameLineCount}`,
    `  different line count: ${summary.differentLineCount} (max delta ${summary.maxLineCountDelta})`,
    `  not found in PDF: ${summary.notFound}`,
  ];
  for (const node of report.nodes.filter((entry) => entry.status === "different-line-count").slice(0, 10)) {
    lines.push(
      `  - ${node.slideId}/${node.nodeId}: expected ${node.expected.length} lines, saw ${node.observed.length}`,
    );
  }
  return lines.join("\n");
}

if (import.meta.main) {
  const { values } = parseArgs({
    options: {
      layout: { type: "string" },
      pdf: { type: "string" },
      viewer: { type: "string", default: "unknown" },
      out: { type: "string" },
      "max-drift": { type: "string" },
    },
  });
  if (!values.layout || !values.pdf) {
    console.error(
      "Usage: line-break-drift --layout <deck.layout.json> --pdf <viewer.pdf> [--viewer name] [--out file] [--max-drift 0.1]",
    );
    process.exit(2);
  }
  const snapshot = JSON.parse(await readFile(resolve(values.layout), "utf8")) as LayoutSnapshot;
  const report = await lineBreakDriftFromPdf(snapshot, resolve(values.pdf), values.viewer);
  if (values.out) await writeFile(resolve(values.out), `${JSON.stringify(report, null, 2)}\n`, "utf8");
  console.log(formatDriftSummary(report));
  const limit = values["max-drift"] === undefined ? undefined : Number.parseFloat(values["max-drift"]);
  if (limit !== undefined && report.summary.driftRate > limit) {
    console.error(`Drift ${report.summary.driftRate.toFixed(3)} exceeds --max-drift ${limit}.`);
    process.exit(1);
  }
}
