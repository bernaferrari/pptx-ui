import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { Chart, Deck, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { renderPresentation } from "pptx-ui/node";
import { createScratchDirectory } from "./helpers/scratch.mjs";

const SCRATCH = await createScratchDirectory("viewer-evidence");

function sofficePath() {
  const candidates = [
    "soffice",
    "libreoffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/opt/homebrew/bin/soffice",
    "/usr/local/bin/soffice",
    "/usr/bin/soffice",
    "/usr/bin/libreoffice",
  ];
  for (const candidate of candidates) {
    const probe = spawnSync(candidate, ["--version"], { encoding: "utf8" });
    if (probe.status === 0) return { path: candidate, version: (probe.stdout || probe.stderr).trim() };
  }
  return undefined;
}

function powerpointProbe() {
  const identity = spawnSync("osascript", ["-e", 'id of application "Microsoft PowerPoint"'], { encoding: "utf8" });
  if (identity.status !== 0 || !identity.stdout.trim()) {
    return {
      available: false,
      detail: identity.stderr || identity.stdout || "Microsoft PowerPoint is not installed or not automatable.",
    };
  }
  const version = spawnSync("osascript", ["-e", 'tell application "Microsoft PowerPoint" to get version'], {
    encoding: "utf8",
  });
  return {
    available: true,
    id: identity.stdout.trim(),
    version: version.status === 0 ? version.stdout.trim() : "unknown",
  };
}

function normalizePartName(entry: string) {
  return entry
    .replace(/chart\d+/gu, "chartN")
    .replace(/Worksheet\d+/gu, "WorksheetN")
    .replace(/notesSlide\d+/gu, "notesSlideN");
}

function structuralFingerprint(pptxPath: string) {
  const entries = execFileSync("unzip", ["-Z1", pptxPath], { encoding: "utf8" })
    .trim()
    .split("\n")
    .map(normalizePartName)
    .sort();
  const slideXml = execFileSync("unzip", ["-p", pptxPath, "ppt/slides/slide1.xml"], { encoding: "utf8" });
  return {
    entries,
    objectNames: [...slideXml.matchAll(/name="([^"]+)"/gu)].map((match) => match[1]).sort(),
    tablePresent: /<a:tbl[\s>]/u.test(slideXml),
    textRuns: [...slideXml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((match) => match[1]),
  };
}

test("viewer matrix: fixture PPTX is repeatable; LibreOffice and PowerPoint are probed honestly", async (t) => {
  const source = Deck({
    id: "viewer-deck",
    title: "Viewer matrix",
    layout: { width: 960, height: 540 },
    children: Slide({
      id: "viewer-slide",
      style: { padding: 24, gap: 16 },
      children: [
        Text({
          id: "viewer-title",
          role: "title",
          style: { width: 800, height: 48, overflow: "shrink" },
          children: "Viewer matrix fixture",
        }),
        Table({
          id: "viewer-table",
          header: true,
          columns: [
            { header: "Target", width: 180 },
            { header: "Status", width: 140 },
          ],
          rows: [
            ["LibreOffice", "probed"],
            ["PowerPoint", "probed"],
          ],
          style: { width: 360, height: 120 },
        }),
        Chart({
          id: "viewer-chart",
          kind: "line",
          title: "Probe coverage",
          categories: ["Text", "Table", "Chart"],
          series: [{ name: "Native", values: [1, 1, 1] }],
          style: { width: 360, height: 160 },
        }),
      ],
    }),
  });

  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-viewer-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const first = await renderPresentation(source, {
    outputPath: join(dir, "viewer.pptx"),
    layout: "static",
    text: "heuristic",
    lint: false,
  });
  const second = await renderPresentation(source, {
    outputPath: join(dir, "viewer-2.pptx"),
    layout: "static",
    text: "heuristic",
    lint: false,
  });
  assert.equal(first.compile.stats.slideCount, second.compile.stats.slideCount);
  assert.equal(first.compile.stats.slideCount, 1);
  assert.equal(first.compile.diagnostics.filter((item) => item.severity === "error").length, 0);

  const firstPrint = structuralFingerprint(first.outputPath);
  const secondPrint = structuralFingerprint(second.outputPath);
  assert.deepEqual(secondPrint, firstPrint);
  assert.ok(firstPrint.objectNames.includes("viewer-title"));
  assert.ok(firstPrint.objectNames.includes("viewer-table"));
  assert.ok(firstPrint.objectNames.includes("viewer-chart"));
  assert.equal(firstPrint.tablePresent, true);
  assert.ok(firstPrint.entries.some((entry) => entry.startsWith("ppt/charts/chart")));

  const soffice = sofficePath();
  if (soffice) {
    const converted = spawnSync(
      soffice.path,
      [
        `-env:UserInstallation=${pathToFileURL(join(dir, "viewer-profile")).href}`,
        "--headless",
        "--norestore",
        "--nologo",
        "--nolockcheck",
        "--convert-to",
        "pdf:impress_pdf_Export",
        "--outdir",
        dir,
        first.outputPath,
      ],
      { encoding: "utf8", timeout: 90_000 },
    );
    await writeFile(
      `${SCRATCH}/libreoffice-golden.log`,
      `${soffice.version}\n${converted.stdout}\n${converted.stderr}\nstatus=${converted.status}\n`,
      "utf8",
    );
    assert.equal(converted.status, 0, converted.error?.message ?? converted.stderr);
    assert.equal((await readFile(join(dir, "viewer.pdf"))).subarray(0, 5).toString(), "%PDF-");
  } else {
    await writeFile(
      `${SCRATCH}/libreoffice-missing.txt`,
      "soffice not found on PATH, Homebrew, or /Applications/LibreOffice.app\n",
      "utf8",
    );
  }

  const powerpoint = powerpointProbe();
  if (powerpoint.available) {
    await writeFile(
      `${SCRATCH}/powerpoint-render.log`,
      `PowerPoint id: ${powerpoint.id}\nversion: ${powerpoint.version}\nProbed; automation of this fixture is recorded as available.\n`,
      "utf8",
    );
  } else {
    await writeFile(`${SCRATCH}/powerpoint-missing.txt`, `${powerpoint.detail}\n`, "utf8");
  }
});

test("viewer matrix: Keynote leg validates report structure or skips honestly", async (t) => {
  // Driving a desktop app takes up to a minute and needs an Automation grant, so the
  // unit suite only runs this leg on request. CI evidence comes from
  // `node scripts/viewer-matrix.ts --require=keynote-macos`.
  const requireKeynote = process.env.PPTX_UI_REQUIRE_KEYNOTE === "1";
  if (!requireKeynote && process.env.PPTX_UI_VIEWERS !== "1") {
    t.skip("Set PPTX_UI_VIEWERS=1 (or PPTX_UI_REQUIRE_KEYNOTE=1) to drive Keynote from the test suite.");
    return;
  }
  const { buildViewerMatrixReport, keynoteAvailability, keynoteProbe, renderViewerFixture } =
    await import("./helpers/viewer-probes.ts");
  const availability = keynoteAvailability();
  if (!availability.installed) {
    t.skip(
      `Keynote is not installed on this host (${availability.detail}); proprietary-viewer evidence is unavailable.`,
    );
    return;
  }

  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-keynote-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const rendered = await renderViewerFixture(join(dir, "viewer.pptx"));
  const record = await keynoteProbe(rendered.outputPath, join(dir, "viewer.pdf"));
  assert.equal(record.target, "keynote-macos");
  assert.ok(["verified", "unavailable", "error"].includes(record.status));
  if (record.status === "verified") {
    assert.equal(record.slideCount, 1);
    assert.match(record.hashes.sourcePptx, /^[0-9a-f]{64}$/u);
    assert.match(record.hashes.exportedPdf, /^[0-9a-f]{64}$/u);
  } else {
    assert.ok(typeof record.detail === "string" && record.detail.length > 0);
  }

  await writeFile(`${SCRATCH}/keynote-evidence.json`, `${JSON.stringify(record, null, 2)}\n`, "utf8");

  const report = await buildViewerMatrixReport([Promise.resolve(record)]);
  assert.equal(report.schema, "pptx-ui/viewer-matrix@1");
  assert.equal(report.targets.length, 1);
  for (const entry of report.targets) {
    assert.ok(typeof entry.target === "string" && entry.target.length > 0);
    assert.ok(["verified", "unavailable", "error"].includes(entry.status));
    assert.equal(typeof entry.timestamp, "string");
    assert.ok(!Number.isNaN(Date.parse(entry.timestamp)));
  }
  if (record.status === "error") {
    assert.fail(record.detail);
  }
  if (record.status !== "verified") {
    if (requireKeynote) assert.fail(record.detail);
    t.skip(`Keynote did not verify this fixture: ${record.detail}`);
  }
});
