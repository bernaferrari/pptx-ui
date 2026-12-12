import { mkdir, stat, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { startStudioServer } from "@pptx-ui/cli";
import { studioStarterDeckSpec } from "pptx-ui/studio-protocol";
import { applyDeckPatch, fromDeckSpec } from "@pptx-ui/core";
import { isStudioCompileResponse } from "pptx-ui/studio-protocol";

type Server = Awaited<ReturnType<typeof startStudioServer>>;
import type { DeckSpec } from "@pptx-ui/core";
import type { StudioCompileSuccess, StudioTarget, StudioArtifactKind } from "pptx-ui/studio-protocol";

const origin = "http://studio-smoke.local";
const targets = ["wide", "standard", "portrait"] as const;
const expectedArtifacts = new Set<StudioArtifactKind>([
  "pptx",
  "html",
  "manifest",
  "diagnostics",
  "layout",
  "deckspec",
]);
const startedAt = Date.now();
const timings: Record<string, number> = {};
let sessionDirectory;
let server: Server | undefined;

function invariant(condition: unknown, message: string): asserts condition {
  if (!condition) throw new Error(message);
}

async function authenticatedFetch(url: string, token: string, init: RequestInit = {}) {
  const headers = new Headers(init.headers);
  headers.set("Authorization", `Bearer ${token}`);
  headers.set("Origin", origin);
  return fetch(url, { ...init, headers, cache: "no-store" });
}

async function compile(server: Server, document: DeckSpec, target: StudioTarget) {
  const response = await authenticatedFetch(`${server.url}/api/studio/runs`, server.token, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      schemaVersion: 1,
      document,
      target,
      sourceRevision: document.provenance.revision,
      strict: true,
    }),
  });
  const payload = await response.json();
  invariant(response.status === 201, `Studio ${target} compile returned HTTP ${response.status}.`);
  invariant(isStudioCompileResponse(payload) && payload.ok, `Studio ${target} compile returned an invalid response.`);
  invariant(payload.sourceRevision === document.provenance.revision, `Studio ${target} source revision drifted.`);
  invariant(payload.target === target, `Studio ${target} response returned the wrong target.`);
  invariant(
    payload.stats.overflowCount === 0,
    `Studio ${target} compile has ${payload.stats.overflowCount} overflows.`,
  );
  invariant(
    !payload.diagnostics.some((item) => item.severity === "error"),
    `Studio ${target} compile has blocking diagnostics.`,
  );
  invariant(
    new Set(payload.artifacts.map((item) => item.kind)).size === expectedArtifacts.size,
    `Studio ${target} artifact count is incomplete.`,
  );
  for (const kind of expectedArtifacts)
    invariant(
      payload.artifacts.some((item) => item.kind === kind),
      `Studio ${target} is missing ${kind}.`,
    );
  return payload;
}

async function downloadArtifact(server: Server, run: StudioCompileSuccess, kind: StudioArtifactKind) {
  const descriptor = run.artifacts.find((item) => item.kind === kind);
  invariant(descriptor, `Smoke run has no ${kind} artifact.`);
  const response = await authenticatedFetch(`${server.url}${descriptor.url}`, server.token);
  invariant(response.ok, `Downloading ${kind} returned HTTP ${response.status}.`);
  const bytes = new Uint8Array(await response.arrayBuffer());
  invariant(bytes.byteLength === descriptor.bytes, `${kind} byte count does not match its descriptor.`);
  return bytes;
}

try {
  const serviceStart = Date.now();
  server = await startStudioServer({ allowedOrigins: [origin] });
  sessionDirectory = server.sessionDirectory;
  timings.serviceStartupMs = Date.now() - serviceStart;

  const runs: Partial<Record<StudioTarget, StudioCompileSuccess>> = {};
  for (const target of targets) {
    const targetStart = Date.now();
    runs[target] = await compile(server, studioStarterDeckSpec, target);
    timings[`${target}CompileMs`] = Date.now() - targetStart;
  }

  const wide = runs.wide;
  invariant(wide, "Missing wide run.");
  for (const kind of expectedArtifacts) {
    const bytes = await downloadArtifact(server, wide, kind);
    if (kind === "pptx") invariant(bytes[0] === 0x50 && bytes[1] === 0x4b, "PPTX artifact is not a ZIP package.");
    if (kind === "html")
      invariant(
        new TextDecoder().decode(bytes).includes("<!doctype html>"),
        "HTML artifact is not a rendered document.",
      );
  }

  const deckSpecBytes = await downloadArtifact(server, wide, "deckspec");
  const imported = JSON.parse(new TextDecoder().decode(deckSpecBytes));
  fromDeckSpec(imported);
  invariant(
    imported.provenance.revision === studioStarterDeckSpec.provenance.revision,
    "DeckSpec reimport changed semantic revision.",
  );

  const patched = applyDeckPatch(studioStarterDeckSpec, {
    schemaVersion: 1,
    id: "studio-smoke:set-title",
    actor: "studio-smoke",
    reason: "Verify semantic edit and inverse undo.",
    baseRevision: studioStarterDeckSpec.provenance.revision,
    operations: [
      {
        type: "set-text",
        targetId: "studio-metrics--header--title",
        text: "A semantic edit compiled into native presentation output.",
      },
    ],
  });
  invariant(
    patched.revision !== studioStarterDeckSpec.provenance.revision,
    "Smoke patch did not change the semantic revision.",
  );
  const incrementalStart = Date.now();
  const patchedRun = await compile(server, patched.document, "wide");
  timings.incrementalCompileMs = Date.now() - incrementalStart;
  invariant(patchedRun.sourceRevision === patched.revision, "Incremental compile did not use the patch revision.");
  const restored = applyDeckPatch(patched.document, patched.inverse);
  invariant(
    restored.revision === studioStarterDeckSpec.provenance.revision,
    "Inverse patch did not restore the starter revision.",
  );

  await server.close();
  server = undefined;
  let sessionStillExists = true;
  try {
    await stat(sessionDirectory);
  } catch (error) {
    if (error && typeof error === "object" && "code" in error && error.code === "ENOENT") sessionStillExists = false;
    else throw error;
  }
  invariant(!sessionStillExists, "Studio server left its temporary session directory behind.");

  const summary = {
    schemaVersion: 1,
    ok: true,
    product: "pptx-ui-studio",
    targets,
    slideCount: wide.stats.slideCount,
    artifactKinds: [...expectedArtifacts].sort(),
    blockingDiagnostics: 0,
    overflowCount: 0,
    semanticPatchAndUndo: true,
    deckSpecReimport: true,
    sessionCleanup: true,
    timings: { ...timings, totalMs: Date.now() - startedAt },
    runtime: { node: process.version, platform: process.platform, arch: process.arch },
  };
  const outputPath = resolve("artifacts", "studio-smoke.json");
  await mkdir(resolve("artifacts"), { recursive: true });
  await writeFile(outputPath, `${JSON.stringify(summary, null, 2)}\n`, "utf8");
  console.log(
    `Studio smoke passed: ${targets.length} targets, ${expectedArtifacts.size} artifact kinds, patch+undo, reimport, cleanup.`,
  );
  console.log(`Evidence: ${outputPath}`);
} finally {
  if (server) await server.close();
}
