import { spawnSync } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { access, copyFile, readFile, rm } from "node:fs/promises";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { Chart, Deck, Slide, Table, Text } from "@pptx-ui/jsx";
import { renderPresentation } from "@pptx-ui/node";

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
}

export async function renderViewerFixture(outputPath) {
  return renderPresentation(buildViewerFixtureDeck(), {
    outputPath,
    layout: "static",
    text: "heuristic",
    lint: false,
  });
}

function runAppleScript(args, timeoutMs) {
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
  if (result.signal !== null || result.timedOut) {
    return {
      ok: false,
      detail: result.timedOut
        ? `osascript timed out after ${timeoutMs}ms (automation permission prompt unanswered or viewer hung)`
        : `osascript terminated by signal ${result.signal}`,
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

function runOsaScript(scriptLines, timeoutMs) {
  return runAppleScript(
    scriptLines.flatMap((line) => ["-e", line]),
    timeoutMs,
  );
}

function applicationIdentity(applicationName) {
  const identity = runOsaScript([`id of application "${applicationName}"`], PROBE_TIMEOUT_MS);
  return { installed: identity.ok, detail: identity.detail };
}

export function keynoteAvailability() {
  return applicationIdentity("Keynote");
}

async function sha256File(path) {
  return createHash("sha256")
    .update(await readFile(path))
    .digest("hex");
}

export async function keynoteProbe(pptxPath, pdfPath) {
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

export function powerpointProbeRecord() {
  const identity = applicationIdentity("Microsoft PowerPoint");
  if (!identity.installed) {
    return {
      target: "powerpoint-macos",
      status: "unavailable",
      detail: `Microsoft PowerPoint is not installed or not automatable on this host (${identity.detail}).`,
      timestamp: new Date().toISOString(),
    };
  }
  const version = runOsaScript(['tell application "Microsoft PowerPoint" to get version'], PROBE_TIMEOUT_MS);
  return {
    target: "powerpoint-macos",
    status: "unavailable",
    detail: `Installed (version ${version.ok ? version.stdout.trim() : "unknown"}); automated fixture rendering is not implemented yet and awaits a dedicated worker.`,
    timestamp: new Date().toISOString(),
  };
}

export function libreofficeProbeRecord() {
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
      return {
        target: "libreoffice",
        status: "unavailable",
        detail: `Installed (${(probe.stdout || probe.stderr).trim()}); headless conversion runs in the renderer suite but the viewer-matrix evidence worker is not implemented yet.`,
        timestamp: new Date().toISOString(),
      };
    }
  }
  return {
    target: "libreoffice",
    status: "unavailable",
    detail: "soffice not found on PATH, Homebrew, or /Applications/LibreOffice.app.",
    timestamp: new Date().toISOString(),
  };
}

export function googleSlidesProbeRecord() {
  return {
    target: "google-slides",
    status: "unavailable",
    detail:
      "Web viewer; never automatable from this runner. Requires the documented manual import procedure performed by a human.",
    timestamp: new Date().toISOString(),
  };
}

export async function buildViewerMatrixReport(probes) {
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
