#!/usr/bin/env node
// Export every built gallery deck through each available viewer and measure
// line-break drift against the layout sidecar the build wrote.
//
//   pnpm gallery && node scripts/viewer-gallery-drift.ts [--max-drift 0.1]
//
// Writes artifacts/viewers/gallery/<viewer>/<deck>.line-breaks.json and a
// summary.json. Viewers that are not installed are recorded as unavailable.
import { access, mkdir, mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import type { LayoutSnapshot, LineBreakDriftReport } from "@pptx-ui/core";
import { keynoteProbe, libreofficeProbeRecord, powerpointProbeRecord } from "../tests/helpers/viewer-probes.ts";
import { lineBreakDriftFromPdf } from "./line-break-drift.ts";

const { values } = parseArgs({ options: { "max-drift": { type: "string" } } });
const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const galleryDist = resolve(root, "examples", "gallery", "dist");
const outputRoot = resolve(root, "artifacts", "viewers", "gallery");

const decks = (await readdir(galleryDist, { withFileTypes: true }))
  .filter((entry) => entry.isDirectory())
  .map((entry) => entry.name)
  .sort();
if (decks.length === 0) throw new Error("No gallery decks found. Run `pnpm gallery` first.");

type Exporter = (
  pptx: string,
  work: string,
  stem: string,
) => Promise<{ status: string; detail?: string | undefined; pdf: string }>;
const exporters: Record<string, Exporter> = {
  "keynote-macos": async (pptx, work, stem) => {
    const pdf = join(work, `${stem}.keynote.pdf`);
    const result = await keynoteProbe(pptx, pdf);
    return { status: result.status, detail: result.detail, pdf };
  },
  [process.platform === "win32" ? "powerpoint-windows" : "powerpoint-macos"]: async (pptx, work, stem) => {
    const pdf = join(work, `${stem}.powerpoint.pdf`);
    const result = await powerpointProbeRecord(pptx, pdf);
    return { status: result.status, detail: result.detail, pdf };
  },
  libreoffice: async (pptx, work, stem) => {
    const directory = join(work, `${stem}-libreoffice`);
    const result = await libreofficeProbeRecord(pptx, directory);
    const name = (await readdir(directory).catch(() => [] as string[])).find((file) => file.endsWith(".pdf"));
    return { status: result.status, detail: result.detail, pdf: join(directory, name ?? "missing.pdf") };
  },
};

interface DeckRow {
  readonly deck: string;
  readonly status: string;
  readonly detail?: string | undefined;
  readonly summary?: LineBreakDriftReport["summary"];
}

const work = await mkdtemp(join(tmpdir(), "pptx-ui-gallery-drift-"));
const summary: Record<string, { status: string; decks: DeckRow[]; driftRate?: number }> = {};
try {
  for (const [viewer, exportDeck] of Object.entries(exporters)) {
    const rows: DeckRow[] = [];
    let compared = 0;
    let exact = 0;
    for (const deck of decks) {
      const pptx = join(galleryDist, deck, `${deck}.pptx`);
      const layoutPath = join(galleryDist, deck, `${deck}.layout.json`);
      try {
        await access(pptx);
        await access(layoutPath);
      } catch {
        rows.push({ deck, status: "skipped", detail: "missing .pptx or .layout.json sidecar" });
        continue;
      }
      const exported = await exportDeck(pptx, work, deck);
      if (exported.status !== "verified") {
        rows.push({ deck, status: exported.status, detail: exported.detail });
        // An absent viewer is absent for every deck; record it once.
        if (exported.status === "unavailable") break;
        continue;
      }
      const snapshot = JSON.parse(await readFile(layoutPath, "utf8")) as LayoutSnapshot;
      const report = await lineBreakDriftFromPdf(snapshot, exported.pdf, viewer);
      await mkdir(join(outputRoot, viewer), { recursive: true });
      await writeFile(join(outputRoot, viewer, `${deck}.line-breaks.json`), `${JSON.stringify(report, null, 2)}\n`);
      compared += report.summary.compared;
      exact += report.summary.exact;
      rows.push({ deck, status: "verified", summary: report.summary });
    }
    const verified = rows.some((row) => row.status === "verified");
    summary[viewer] = {
      status: verified ? "verified" : (rows[0]?.status ?? "unavailable"),
      decks: rows,
      ...(verified ? { driftRate: compared === 0 ? 0 : (compared - exact) / compared } : {}),
    };
  }
} finally {
  await rm(work, { recursive: true, force: true });
}

await mkdir(outputRoot, { recursive: true });
await writeFile(
  join(outputRoot, "summary.json"),
  `${JSON.stringify({ schema: "pptx-ui/gallery-drift@1", generatedAt: new Date().toISOString(), viewers: summary }, null, 2)}\n`,
);

let failed = false;
const limit = values["max-drift"] === undefined ? undefined : Number.parseFloat(values["max-drift"]);
for (const [viewer, entry] of Object.entries(summary)) {
  if (entry.driftRate === undefined) {
    console.log(`${viewer}: ${entry.status}${entry.decks[0]?.detail ? ` — ${entry.decks[0].detail}` : ""}`);
    continue;
  }
  console.log(`${viewer}: ${(entry.driftRate * 100).toFixed(1)}% of text nodes break differently from layout`);
  for (const row of entry.decks) {
    const detail = row.summary
      ? `${row.summary.exact}/${row.summary.compared} exact, max line delta ${row.summary.maxLineCountDelta}`
      : `${row.status}${row.detail ? ` — ${row.detail}` : ""}`;
    console.log(`  ${row.deck.padEnd(18)} ${detail}`);
  }
  if (limit !== undefined && entry.driftRate > limit) {
    console.error(`${viewer} drift ${entry.driftRate.toFixed(3)} exceeds --max-drift ${limit}.`);
    failed = true;
  }
}
if (failed) process.exitCode = 1;
