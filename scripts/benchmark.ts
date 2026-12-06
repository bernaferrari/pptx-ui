import { mkdir, writeFile } from "node:fs/promises";
import { performance } from "node:perf_hooks";
import { resolve } from "node:path";
import { compile } from "@pptx-ui/core";
import { StaticLayoutEngine, YogaLayoutEngine } from "@pptx-ui/layout";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "@pptx-ui/text";
import { deck } from "../examples/research-deck/dist/deck.js";

const runs = Math.max(5, Number.parseInt(process.env.PPTX_UI_BENCH_RUNS ?? "40", 10));
const warmups = Math.min(8, Math.max(3, Math.floor(runs / 8)));

function percentile(values: readonly number[], fraction: number) {
  const sorted = [...values].sort((a, b) => a - b);
  const index = Math.min(sorted.length - 1, Math.max(0, Math.ceil(sorted.length * fraction) - 1));
  return sorted[index] ?? 0;
}

function round(value: number) {
  return Math.round(value * 100) / 100;
}

function runCase(
  name: string,
  layout: import("@pptx-ui/core").LayoutEngine,
  createMeasurer: () => import("@pptx-ui/core").TextMeasurer,
) {
  const measurer = createMeasurer();
  for (let index = 0; index < warmups; index += 1) {
    compile(deck, { layoutEngine: layout, textMeasurer: measurer });
  }

  const samples = [];
  let result;
  for (let index = 0; index < runs; index += 1) {
    const start = performance.now();
    result = compile(deck, { layoutEngine: layout, textMeasurer: measurer });
    samples.push(performance.now() - start);
  }
  if (!result) throw new Error("Benchmark did not produce a compile result.");

  return {
    name,
    runs,
    warmups,
    slideCount: result.stats.slideCount,
    nodeCount: result.stats.nodeCount,
    errors: result.diagnostics.filter((diagnostic) => diagnostic.severity === "error").length,
    warnings: result.diagnostics.filter((diagnostic) => diagnostic.severity === "warning").length,
    milliseconds: {
      min: round(Math.min(...samples)),
      median: round(percentile(samples, 0.5)),
      p95: round(percentile(samples, 0.95)),
      max: round(Math.max(...samples)),
    },
  };
}

const report = {
  schemaVersion: 1,
  note: "Compiler/layout/text benchmark only. It excludes PPTX ZIP writing, image conversion and viewer rendering.",
  environment: {
    node: process.version,
    platform: process.platform,
    arch: process.arch,
  },
  cases: [
    runCase("static + heuristic text", new StaticLayoutEngine(), () => new HeuristicTextMeasurer()),
    runCase("static + Skia text (warm cache)", new StaticLayoutEngine(), () => new SkiaTextMeasurer()),
    runCase("Yoga + Skia text (warm cache)", await YogaLayoutEngine.create(), () => new SkiaTextMeasurer()),
  ],
};

const output = resolve("artifacts/pptx-ui-alpha-benchmark.json");
await mkdir(resolve("artifacts"), { recursive: true });
await writeFile(output, `${JSON.stringify(report, null, 2)}\n`, "utf8");
for (const item of report.cases) {
  console.log(
    `${item.name}: median ${item.milliseconds.median}ms · p95 ${item.milliseconds.p95}ms · ${item.nodeCount} nodes`,
  );
}
console.log(`Benchmark report: ${output}`);
