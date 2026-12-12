import { readdir, readFile, stat, writeFile, mkdir } from "node:fs/promises";
import { performance } from "node:perf_hooks";
import { cpus, totalmem } from "node:os";
import { resolve } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { startStudioServer } from "@pptx-ui/cli";
import { studioStarterDeckSpec } from "pptx-ui/studio-protocol";
import { applyDeckPatch, fromDeckSpec, toDeckSpec } from "@pptx-ui/core";

import type { DeckSpec, RawElement } from "@pptx-ui/core";
import { isStudioCompileResponse, type StudioTarget } from "pptx-ui/studio-protocol";
type Server = Awaited<ReturnType<typeof startStudioServer>>;
const origin = "http://studio-benchmark.local";
const sampleCount = Math.max(5, Number.parseInt(process.env.PPTX_UI_STUDIO_BENCH_RUNS ?? "10", 10));
const editCount = Math.max(20, Number.parseInt(process.env.PPTX_UI_STUDIO_BENCH_EDITS ?? "100", 10));
const referenceMachine = process.env.PPTX_UI_BENCH_REFERENCE ?? "local development machine";

const budgets = Object.freeze({
  serviceStartupMs: 2_000,
  firstCompileP95Ms: 3_000,
  incrementalCompileP95Ms: 1_500,
  targetSwitchP95Ms: 2_000,
  twentySlideCompileP95Ms: 8_000,
  maxCompletedRunDirectories: 10,
  initialJavaScriptBytes: 350_000,
  initialCssBytes: 100_000,
});

function invariant(condition: unknown, message: string): asserts condition {
  if (!condition) throw new Error(message);
}

function percentile(values: readonly number[], fraction: number) {
  const ordered = [...values].sort((left, right) => left - right);
  return ordered[Math.min(ordered.length - 1, Math.max(0, Math.ceil(ordered.length * fraction) - 1))] ?? 0;
}

function round(value: number) {
  return Math.round(value * 100) / 100;
}

function summarize(samples: readonly number[]) {
  return {
    samples: samples.length,
    medianMs: round(percentile(samples, 0.5)),
    p95Ms: round(percentile(samples, 0.95)),
    maxMs: round(Math.max(...samples)),
  };
}

function cloneSlide(element: RawElement, fromId: string, toId: string): RawElement {
  const props = { ...element.props };
  if (typeof props.id === "string") {
    props.id =
      props.id === fromId
        ? toId
        : props.id.startsWith(`${fromId}--`)
          ? `${toId}${props.id.slice(fromId.length)}`
          : `${toId}--${props.id}`;
  }
  return Object.freeze({
    ...element,
    props: Object.freeze(props),
    children: Object.freeze(
      element.children.map((child) =>
        child && typeof child === "object" && !Array.isArray(child) && "type" in child
          ? cloneSlide(child, fromId, toId)
          : child,
      ),
    ),
  });
}

function documentWithSlides(count: number) {
  const starter = fromDeckSpec(studioStarterDeckSpec);
  const sourceSlide = starter.children.find(
    (child): child is RawElement => !!child && typeof child === "object" && "type" in child && child.type === "slide",
  );
  invariant(sourceSlide, "Studio benchmark fixture has no slide to clone.");
  const sourceId = sourceSlide.props.id;
  invariant(typeof sourceId === "string", "Studio benchmark fixture slide has no explicit id.");
  const children = Array.from({ length: count }, (_, index) =>
    cloneSlide(sourceSlide, sourceId, `benchmark-slide-${index + 1}`),
  );
  return toDeckSpec(Object.freeze({ ...starter, children: Object.freeze(children) }), {
    source: `studio-benchmark-${count}`,
  });
}

async function authenticatedFetch(server: Server, path: string, init: RequestInit = {}) {
  const headers = new Headers(init.headers);
  headers.set("Authorization", `Bearer ${server.token}`);
  headers.set("Origin", origin);
  return fetch(`${server.url}${path}`, { ...init, headers, cache: "no-store" });
}

async function compile(server: Server, document: DeckSpec, target: StudioTarget, documentKey: string) {
  const started = performance.now();
  const { response, payload } = await submitCompile(server, document, target, documentKey);
  invariant(
    response.status === 201 && isStudioCompileResponse(payload) && payload.ok,
    `Studio benchmark compile failed with HTTP ${response.status}.`,
  );
  invariant(
    !payload.diagnostics.some((item) => item.severity === "error"),
    "Studio benchmark compile produced a blocking diagnostic.",
  );
  return performance.now() - started;
}

async function submitCompile(server: Server, document: DeckSpec, target: StudioTarget, documentKey: string) {
  const response = await authenticatedFetch(server, "/api/studio/runs", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      schemaVersion: 1,
      document,
      target,
      sourceRevision: document.provenance.revision,
      documentKey,
      strict: true,
    }),
  });
  const payload = await response.json();
  return { response, payload };
}

async function websiteTransferSizes() {
  const assetsDirectory = resolve("website/dist/assets");
  let names;
  try {
    names = await readdir(assetsDirectory);
  } catch {
    throw new Error("Build the website before running the Studio benchmark (pnpm website:build).");
  }
  const html = await readFile(resolve("website/dist/index.html"), "utf8");
  const initialAssets = new Set(
    [...html.matchAll(/(?:src|href)="\/?(assets\/[^"]+\.(?:js|css))"/gu)].map((match) => match[1]),
  );
  let totalJavaScriptBytes = 0;
  let totalCssBytes = 0;
  let initialJavaScriptBytes = 0;
  let initialCssBytes = 0;
  for (const name of names) {
    const info = await stat(resolve(assetsDirectory, name));
    if (name.endsWith(".js")) totalJavaScriptBytes += info.size;
    if (name.endsWith(".css")) totalCssBytes += info.size;
    if (initialAssets.has(`assets/${name}`) && name.endsWith(".js")) initialJavaScriptBytes += info.size;
    if (initialAssets.has(`assets/${name}`) && name.endsWith(".css")) initialCssBytes += info.size;
  }
  return { initialJavaScriptBytes, initialCssBytes, totalJavaScriptBytes, totalCssBytes };
}

const threeSlides = documentWithSlides(3);
const twentySlides = documentWithSlides(20);
let server: Server | undefined;
const startedAt = new Date().toISOString();

try {
  const startupStarted = performance.now();
  server = await startStudioServer({
    allowedOrigins: [origin],
    limits: { maxPendingJobs: 2, maxQueueWaitMs: 10_000 },
  });
  const serviceStartupMs = performance.now() - startupStarted;

  const firstCompileSamples = [];
  for (let index = 0; index < sampleCount; index += 1) {
    firstCompileSamples.push(await compile(server, threeSlides, "wide", `first-${index}`));
  }

  const targetSwitchSamples = [];
  for (let index = 0; index < sampleCount; index += 1) {
    const target = index % 2 === 0 ? "standard" : "portrait";
    targetSwitchSamples.push(await compile(server, threeSlides, target, `target-${index}`));
  }

  const incrementalSamples = [];
  let editingDocument = studioStarterDeckSpec;
  for (let index = 0; index < sampleCount; index += 1) {
    const patched = applyDeckPatch(editingDocument, {
      schemaVersion: 1,
      id: `benchmark-patch-${index}`,
      actor: "studio-benchmark",
      reason: "Measure an incremental semantic text edit.",
      baseRevision: editingDocument.provenance.revision,
      operations: [{ type: "set-text", targetId: "studio-metrics--metric-revenue--value", text: `${index + 1}d` }],
    });
    editingDocument = patched.document;
    incrementalSamples.push(await compile(server, editingDocument, "wide", "incremental"));
  }

  const twentySlideSamples = [];
  for (let index = 0; index < sampleCount; index += 1) {
    twentySlideSamples.push(await compile(server, twentySlides, "wide", `twenty-${index}`));
  }

  let boundedDocument = studioStarterDeckSpec;
  for (let index = 0; index < editCount; index += 1) {
    const patched = applyDeckPatch(boundedDocument, {
      schemaVersion: 1,
      id: `bounded-edit-${index}`,
      actor: "studio-benchmark",
      reason: "Verify bounded run retention across a long edit session.",
      baseRevision: boundedDocument.provenance.revision,
      operations: [{ type: "set-text", targetId: "studio-metrics--metric-revenue--value", text: `${index + 100}h` }],
    });
    boundedDocument = patched.document;
    await compile(server, boundedDocument, "wide", "bounded-session");
  }

  const activeServer = server;
  const saturated = await Promise.all(
    Array.from({ length: 6 }, (_, index) => submitCompile(activeServer, threeSlides, "wide", `saturation-${index}`)),
  );
  const saturationAccepted = saturated.filter(
    ({ response, payload }) => response.status === 201 && payload.ok === true,
  ).length;
  const saturationRejected = saturated.filter(
    ({ response, payload }) => response.status === 413 && payload.code === "LIMIT_EXCEEDED",
  ).length;

  const supersededSecond = applyDeckPatch(studioStarterDeckSpec, {
    schemaVersion: 1,
    id: "benchmark-supersession-second",
    baseRevision: studioStarterDeckSpec.provenance.revision,
    operations: [{ type: "set-text", targetId: "studio-metrics--metric-revenue--value", text: "second" }],
  }).document;
  const supersededThird = applyDeckPatch(supersededSecond, {
    schemaVersion: 1,
    id: "benchmark-supersession-third",
    baseRevision: supersededSecond.provenance.revision,
    operations: [{ type: "set-text", targetId: "studio-metrics--metric-revenue--value", text: "third" }],
  }).document;
  const supersessionFirst = submitCompile(server, studioStarterDeckSpec, "wide", "supersession");
  await delay(20);
  const supersessionResults = await Promise.all([
    supersessionFirst,
    submitCompile(server, supersededSecond, "wide", "supersession"),
    submitCompile(server, supersededThird, "wide", "supersession"),
  ]);
  const supersessionSuccesses = supersessionResults.filter(
    ({ response, payload }) => response.status === 201 && payload.ok === true,
  );
  const supersessionNewestPublished =
    supersessionSuccesses.length === 1 &&
    supersessionSuccesses[0]?.payload.sourceRevision === supersededThird.provenance.revision;
  // A compile response can reach the client just before its post-publish eviction
  // finishes. A subsequent authenticated request crosses the same deterministic
  // eviction boundary that the next real editor action would cross.
  await authenticatedFetch(server, "/api/studio/runs/benchmark-eviction-probe");
  const runEntries = (await readdir(server.sessionDirectory, { withFileTypes: true })).filter((entry) =>
    entry.isDirectory(),
  ).length;
  const transfer = await websiteTransferSizes();

  const measurements = {
    serviceStartupMs: round(serviceStartupMs),
    firstCompile: summarize(firstCompileSamples),
    incrementalCompile: summarize(incrementalSamples),
    targetSwitch: summarize(targetSwitchSamples),
    twentySlideCompile: summarize(twentySlideSamples),
    retainedRunDirectoriesAfterEdits: runEntries,
    saturation: { submitted: saturated.length, accepted: saturationAccepted, rejected: saturationRejected },
    supersession: { submitted: supersessionResults.length, newestPublished: supersessionNewestPublished },
    editCount,
    website: transfer,
  };
  const checks = {
    serviceStartup: measurements.serviceStartupMs < budgets.serviceStartupMs,
    firstCompile: measurements.firstCompile.p95Ms < budgets.firstCompileP95Ms,
    incrementalCompile: measurements.incrementalCompile.p95Ms < budgets.incrementalCompileP95Ms,
    targetSwitch: measurements.targetSwitch.p95Ms < budgets.targetSwitchP95Ms,
    twentySlideCompile: measurements.twentySlideCompile.p95Ms < budgets.twentySlideCompileP95Ms,
    boundedRunDirectories: runEntries <= budgets.maxCompletedRunDirectories,
    boundedPendingQueue: saturationAccepted === 3 && saturationRejected === 3,
    sameDocumentSupersession: supersessionNewestPublished,
    initialJavaScript: transfer.initialJavaScriptBytes < budgets.initialJavaScriptBytes,
    initialCss: transfer.initialCssBytes < budgets.initialCssBytes,
  };
  const report = {
    schemaVersion: 1,
    ok: Object.values(checks).every(Boolean),
    startedAt,
    referenceMachine,
    runtime: {
      node: process.version,
      platform: process.platform,
      arch: process.arch,
      cpu: cpus()[0]?.model ?? "unknown",
      logicalCpuCount: cpus().length,
      memoryBytes: totalmem(),
    },
    fixture: {
      threeSlideNodes: Object.keys(threeSlides.structure.nodes).length,
      twentySlideNodes: Object.keys(twentySlides.structure.nodes).length,
    },
    budgets,
    measurements,
    checks,
  };
  await mkdir(resolve("artifacts"), { recursive: true });
  const output = resolve("artifacts/studio-benchmark.json");
  await writeFile(output, `${JSON.stringify(report, null, 2)}\n`, "utf8");
  console.log(
    `Studio benchmark: startup ${measurements.serviceStartupMs}ms · first p95 ${measurements.firstCompile.p95Ms}ms · incremental p95 ${measurements.incrementalCompile.p95Ms}ms · 20-slide p95 ${measurements.twentySlideCompile.p95Ms}ms.`,
  );
  console.log(
    `Bounded session: ${editCount} edits retained ${runEntries} run directories. Initial website assets: ${transfer.initialJavaScriptBytes} JS bytes, ${transfer.initialCssBytes} CSS bytes.`,
  );
  console.log(`Evidence: ${output}`);
  if (!report.ok) {
    const failed = Object.entries(checks)
      .filter(([, value]) => !value)
      .map(([key]) => key)
      .join(", ");
    throw new Error(`Studio performance budget failed: ${failed}.`);
  }
} finally {
  if (server) await server.close();
}
