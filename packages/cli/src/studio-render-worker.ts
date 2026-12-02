import { parentPort, workerData } from "node:worker_threads";
import { mkdir, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import type { DeckSpec, Diagnostic } from "@pptx-ui/core";
import type { StudioTarget } from "@pptx-ui/core/studio";
import { renderPresentationRun, type PresentationRunArtifact } from "@pptx-ui/node/studio";

interface StudioRenderWorkerInput {
  readonly compiledDocument: DeckSpec;
  readonly sourceDocument: DeckSpec;
  readonly outputDirectory: string;
  readonly target: StudioTarget;
  readonly targetComposerVersion: number;
  readonly patterns: readonly Readonly<{ id: string; version: number }>[];
  readonly strict: boolean;
  readonly testMode?: "hang-before-render";
}

export interface StudioRenderWorkerResult {
  readonly compiledRevision: string;
  readonly artifacts: readonly PresentationRunArtifact[];
  readonly diagnostics: readonly Diagnostic[];
  readonly stats: Readonly<{
    slideCount: number;
    nodeCount: number;
    textNodeCount: number;
    overflowCount: number;
  }>;
}

export type StudioRenderWorkerMessage =
  | Readonly<{ type: "ready" }>
  | Readonly<{ type: "result"; ok: true; result: StudioRenderWorkerResult }>
  | Readonly<{ type: "result"; ok: false }>;

async function render(input: StudioRenderWorkerInput): Promise<StudioRenderWorkerResult> {
  const rendered = await renderPresentationRun(input.compiledDocument, {
    outputDirectory: input.outputDirectory,
    sourceDocument: input.sourceDocument,
    ownedSource: {
      target: input.target,
      targetComposerVersion: input.targetComposerVersion,
      patterns: input.patterns,
    },
    layout: "static",
    text: "heuristic",
    strict: input.strict,
    lint: true,
  });
  return {
    compiledRevision: rendered.compiledRevision,
    artifacts: rendered.artifacts,
    diagnostics: rendered.compile.diagnostics,
    stats: {
      slideCount: rendered.compile.stats.slideCount,
      nodeCount: rendered.compile.stats.nodeCount,
      textNodeCount: rendered.compile.stats.textNodeCount,
      overflowCount: rendered.compile.stats.overflowCount,
    },
  };
}

if (parentPort === null) throw new Error("Studio render worker requires a parent port.");

try {
  const input = workerData as StudioRenderWorkerInput;
  if (input.testMode === "hang-before-render") {
    await mkdir(input.outputDirectory, { recursive: true });
    await writeFile(resolve(input.outputDirectory, "worker-test.partial"), "controlled partial render\n", "utf8");
  }
  parentPort.postMessage({ type: "ready" } satisfies StudioRenderWorkerMessage);
  if (input.testMode === "hang-before-render") {
    await new Promise<never>(() => {
      // A referenced timer keeps the worker alive until the parent proves that
      // Worker.terminate() ends this controlled hang.
      setInterval(() => undefined, 60_000);
    });
  }
  const result = await render(input);
  parentPort.postMessage({ type: "result", ok: true, result } satisfies StudioRenderWorkerMessage);
} catch {
  // The worker boundary deliberately does not expose renderer stacks or paths.
  parentPort.postMessage({ type: "result", ok: false } satisfies StudioRenderWorkerMessage);
} finally {
  parentPort.close();
}
