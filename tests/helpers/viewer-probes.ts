import { spawnSync } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { access, copyFile, mkdir, readFile, rm } from "node:fs/promises";
import { basename, dirname, join } from "node:path";
import { pathToFileURL, fileURLToPath } from "node:url";
import { Chart, Deck, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { renderPresentation } from "pptx-ui/node";

interface ViewerObservation {
  target: string;
  timestamp: string;
  versions?: Record<string, string>;
}
type ViewerResult = ViewerObservation &
  (
    | { status: "verified"; slideCount: number; hashes: { sourcePptx: string; exportedPdf: string }; detail?: never }
    | { status: "unavailable" | "error"; detail: string }
  );
const OSCRIPT_TIMEOUT_MS = 45_000;
const PROBE_TIMEOUT_MS = 15_000;
/**
 * Fixture deck shared by the viewer matrix test and evidence runner: one slide
 * exercising text, table, and chart parts so structural fingerprints and
 * proprietary-viewer exports cover every editable object class.
 */
export function buildViewerFixtureDeck() {
  return Deck({
    id: "viewer-deck",
    compatibility: "native",
    title: "Viewer matrix",
    layout: { width: 960, height: 540 },
    children: Slide({
      id: "viewer-slide",
      reveals: [["viewer-title"]],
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
}

export async function renderViewerFixture(outputPath: string) {
  return renderPresentation(buildViewerFixtureDeck(), {
    outputPath,
    layout: "static",
    text: "heuristic",
    lint: false,
  });
}

function runAppleScript(args: string[], timeoutMs: number) {
  const result = spawnSync("osascript", args, {
    encoding: "utf8",
    timeout: timeoutMs,
  });
  if (result.error) {
    return {
      ok: false,
      detail: `osascript failed to start: ${result.error.message}`,
      stdout: "",
      stderr: "",
    };
  }
  if (result.signal !== null) {
    return {
      ok: false,
      detail: `osascript terminated by signal ${result.signal}`,
      stdout: result.stdout ?? "",
      stderr: result.stderr ?? "",
    };
  }
  return {
    ok: result.status === 0 && Boolean(result.stdout?.trim()),
    detail: result.status === 0 ? "" : (result.stderr || result.stdout || `osascript exited ${result.status}`).trim(),
    stdout: result.stdout ?? "",
    stderr: result.stderr ?? "",
  };
}

function runOsaScript(scriptLines: string[], timeoutMs: number) {
  return runAppleScript(
    scriptLines.flatMap((line) => ["-e", line]),
    timeoutMs,
  );
}

function applicationIdentity(applicationName: string) {
  const identity = runOsaScript([`id of application "${applicationName}"`], PROBE_TIMEOUT_MS);
  return { installed: identity.ok, detail: identity.detail };
}

export function keynoteAvailability() {
  return applicationIdentity("Keynote");
}

async function sha256File(path: string) {
  return createHash("sha256")
    .update(await readFile(path))
    .digest("hex");
}

export async function keynoteProbe(pptxPath: string, pdfPath: string): Promise<ViewerResult> {
  const identity = keynoteAvailability();
  if (!identity.installed) {
    return {
      target: "keynote-macos",
      status: "unavailable",
      detail: `Keynote is not installed or not automatable on this host (${identity.detail}).`,
      timestamp: new Date().toISOString(),
    };
  }

  const versionProbe = runOsaScript(['tell application "Keynote" to get version'], PROBE_TIMEOUT_MS);
  const keynoteVersion = versionProbe.ok ? versionProbe.stdout.trim() : "unknown";

  const fixtureStem = `pptx-ui-probe-${randomUUID()}`;
  const stagedFixture = join(dirname(pptxPath), `${fixtureStem}.pptx`);
  const script = fileURLToPath(new URL("./export-keynote-fixture.applescript", import.meta.url));
  await copyFile(pptxPath, stagedFixture);
  let outcome;
  try {
    outcome = runAppleScript([script, stagedFixture, fixtureStem, pdfPath], OSCRIPT_TIMEOUT_MS);
  } finally {
    await rm(stagedFixture, { force: true });
  }

  if (!outcome.ok) {
    return {
      target: "keynote-macos",
      status: "error",
      detail: outcome.detail || "Keynote automation failed.",
      versions: { keynotemacos: keynoteVersion },
      timestamp: new Date().toISOString(),
    };
  }

  const payload = outcome.stdout.trim();
  if (!payload.startsWith("OK|")) {
    return {
      target: "keynote-macos",
      status: "error",
      detail: `Keynote AppleScript reported failure: ${payload.replace(/^ERROR\|/, "")}`,
      versions: { keynotemacos: keynoteVersion },
      timestamp: new Date().toISOString(),
    };
  }

  try {
    await access(pdfPath);
  } catch {
    return {
      target: "keynote-macos",
      status: "error",
      detail: "Keynote reported success but the exported PDF was not found.",
      versions: { keynotemacos: keynoteVersion },
      timestamp: new Date().toISOString(),
    };
  }

  return {
    target: "keynote-macos",
    status: "verified",
    versions: { keynotemacos: keynoteVersion },
    hashes: {
      sourcePptx: await sha256File(pptxPath),
      exportedPdf: await sha256File(pdfPath),
    },
    slideCount: Number.parseInt(payload.slice(3), 10),
    timestamp: new Date().toISOString(),
  };
}

async function renderedPdf(
  target: string,
  pptxPath: string,
  pdfPath: string,
  versions: Record<string, string>,
  slideCount: number,
): Promise<ViewerResult> {
  const pdf = await readFile(pdfPath).catch(() => undefined);
  const timestamp = new Date().toISOString();
  if (!pdf || pdf.subarray(0, 5).toString() !== "%PDF-" || slideCount !== 1) {
    return {
      target,
      status: "error",
      detail: "Expected a rendered PDF of the one-slide fixture.",
      versions,
      timestamp,
    };
  }
  return {
    target,
    status: "verified",
    versions,
    slideCount,
    hashes: { sourcePptx: await sha256File(pptxPath), exportedPdf: await sha256File(pdfPath) },
    timestamp,
  };
}

export async function powerpointProbeRecord(pptxPath: string, pdfPath: string): Promise<ViewerResult> {
  const windows = process.platform === "win32";
  const target = windows ? "powerpoint-windows" : "powerpoint-macos";
  const timestamp = new Date().toISOString();
  if (!windows && (process.platform !== "darwin" || !applicationIdentity("Microsoft PowerPoint").installed)) {
    return { target, timestamp, status: "unavailable", detail: "PowerPoint is unavailable on this host." };
  }
  const script = fileURLToPath(
    new URL(windows ? "./export-powerpoint-fixture.ps1" : "./export-powerpoint-fixture.applescript", import.meta.url),
  );
  const fixture = join(dirname(pptxPath), `pptx-ui-${randomUUID()}.pptx`);
  await copyFile(pptxPath, fixture);
  try {
    const result = windows
      ? spawnSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-File", script, fixture, pdfPath], {
          encoding: "utf8",
          timeout: 90000,
        })
      : spawnSync("osascript", [script, fixture, pdfPath, basename(fixture)], { encoding: "utf8", timeout: 90000 });
    const output = result.stdout?.trim();
    if (output === "UNAVAILABLE")
      return { target, timestamp, status: "unavailable", detail: "PowerPoint COM is unavailable." };
    const match = /^OK\|(\d+)\|(.+)$/u.exec(output ?? "");
    if (result.status !== 0 || !match)
      return {
        target,
        timestamp,
        status: "error",
        detail: result.error?.message || result.stderr?.trim() || "PowerPoint export failed.",
      };
    return renderedPdf(target, pptxPath, pdfPath, { powerpoint: match[2] ?? "unknown" }, Number(match[1]));
  } finally {
    await rm(fixture, { force: true });
  }
}

export async function libreofficeProbeRecord(pptxPath: string, outputDirectory: string): Promise<ViewerResult> {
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
    const probe = spawnSync(candidate, ["--version"], { encoding: "utf8", timeout: PROBE_TIMEOUT_MS });
    if (probe.error || probe.signal !== null) continue;
    if (probe.status === 0) {
      await mkdir(outputDirectory, { recursive: true });
      const profile = pathToFileURL(join(outputDirectory, "profile")).href;
      const run = spawnSync(
        candidate,
        [
          `-env:UserInstallation=${profile}`,
          "--headless",
          "--convert-to",
          "pdf",
          "--outdir",
          outputDirectory,
          pptxPath,
        ],
        { encoding: "utf8", timeout: 90000 },
      );
      if (run.status !== 0)
        return {
          target: "libreoffice",
          status: "error",
          detail: run.error?.message || run.stderr || "PDF conversion failed.",
          timestamp: new Date().toISOString(),
        };
      const pdfPath = join(outputDirectory, basename(pptxPath, ".pptx") + ".pdf");
      const info = spawnSync("pdfinfo", [pdfPath], { encoding: "utf8", timeout: 15000 });
      return renderedPdf(
        "libreoffice",
        pptxPath,
        pdfPath,
        { libreoffice: probe.stdout.trim() },
        Number(/^Pages:\s+(\d+)/mu.exec(info.stdout ?? "")?.[1]),
      );
    }
  }
  return {
    target: "libreoffice",
    status: "unavailable",
    detail: "soffice not found on PATH, Homebrew, or /Applications/LibreOffice.app.",
    timestamp: new Date().toISOString(),
  };
}

export function googleSlidesProbeRecord(): ViewerResult {
  return {
    target: "google-slides",
    status: "unavailable",
    detail:
      "No Google Slides account configured for this local run. See the dated import results in docs/VIEWER_VALIDATION.md.",
    timestamp: new Date().toISOString(),
  };
}

export async function buildViewerMatrixReport(probes: readonly Promise<ViewerResult>[]) {
  const records = await Promise.all(probes);
  return {
    schema: "pptx-ui/viewer-matrix@1",
    generatedAt: new Date().toISOString(),
    host: {
      platform: process.platform,
      arch: process.arch,
      node: process.version,
    },
    targets: records,
  };
}
