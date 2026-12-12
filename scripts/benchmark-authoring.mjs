// Offline regression suite. Uses the installed MCP tools and inspects actual
// PowerPoint XML. Never sends a brief or slide to a model.
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import JSZip from "jszip";
import { DeckSourceLoader } from "@pptx-ui/cli";
import { McpToolHost } from "@pptx-ui/mcp";
import assert from "node:assert/strict";

const tasks = [
  ["Pitch our seed round to investors", "venture"],
  ["Quarterly board review", "executive"],
  ["Report the results of a scientific study", "research"],
  ["Launch a software product", "product"],
  ["Annual impact report", "annual"],
  ["An architecture portfolio for a courtyard home", "japanese"],
  ["A minimalist Swiss typography study", "swiss"],
  ["Dark analytics dashboard", "midnight"],
  ["A creative festival brand identity", "studio"],
  ["An editorial magazine story", "editorial"],
];

async function trial([brief, expected]) {
  const root = await mkdtemp(join(tmpdir(), "pptx-ui-authoring-"));
  const loader = new DeckSourceLoader();
  const host = new McpToolHost({ root, loadSource: (...args) => loader.load(...args) });
  const started = performance.now();
  const metrics = { brief, expected, calls: 0, responseBytes: 0, refusals: 0, passed: false };
  async function call(name, args) {
    metrics.calls++;
    const result = await host.call(name, args);
    metrics.responseBytes += Buffer.byteLength(JSON.stringify(result.structuredContent));
    if (result.isError) metrics.refusals++;
    assert.ok(!result.isError, result.structuredContent.error);
    return result.structuredContent;
  }
  try {
    const plan = await call("plan_deck", { query: brief });
    metrics.selected = plan.template.name;
    assert.equal(metrics.selected, expected);
    const distinct = [...new Set(plan.slides.map((s) => s.component))];
    for (const name of distinct) {
      const ref = await call("component_reference", { name, detail: "compact" });
      assert.ok(ref.example && ref.props, name);
    }
    const { source } = await call("read_template", { name: metrics.selected });
    await call("create_from_template", { name: metrics.selected, path: "deck.tsx" });
    const { deck, revision } = await call("open_deck", { path: "deck.tsx" });
    const report = await call("review_deck", { deck, mode: "audit" });
    metrics.errors = report.summary.errors;
    metrics.warnings = report.summary.warnings;
    assert.equal(metrics.errors, 0);
    assert.equal(report.revision, revision);
    const sheet = await call("contact_sheet", { deck });
    metrics.slides = sheet.total;
    metrics.approximations = sheet.slides.flatMap((s) => s.approximations).length;
    assert.ok(sheet.total > 1);
    await call("export_deck", { deck, outputPath: "final.pptx" });
    const zip = await JSZip.loadAsync(await readFile(join(root, "final.pptx")));
    const pages = zip.file(/^ppt\/slides\/slide\d+\.xml$/u);
    assert.ok(pages.length >= sheet.total);
    const xml = await Promise.all(pages.map((page) => page.async("string")));
    metrics.editableSlides = xml.filter((slide) => /<a:t>[^<]+/u.test(slide)).length;
    assert.equal(metrics.editableSlides, pages.length);
    assert.equal(await readFile(join(root, "deck.tsx"), "utf8"), source);
    metrics.passed = true;
  } catch (e) {
    metrics.failure = e.message;
  } finally {
    metrics.durationMs = Math.round(performance.now() - started);
    await rm(root, { recursive: true, force: true });
  }
  return metrics;
}

const results = [];
for (const task of tasks) results.push(await trial(task));
const passed = results.filter((r) => r.passed).length;
console.log(JSON.stringify({ format: "pptx-ui/offline-authoring/v1", passed, total: tasks.length, results }, null, 2));
if (passed !== tasks.length) process.exitCode = 1;
