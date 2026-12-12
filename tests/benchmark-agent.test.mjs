import assert from "node:assert/strict";
import test from "node:test";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DeckSourceLoader } from "@pptx-ui/cli";
import { compilePresentation, toPptx } from "pptx-ui";
import { plan, component } from "pptx-ui/guide";
import { reviewDeck } from "pptx-ui/node";
import { scoreTask, sessionEvents, summarizeCalls, taskSource } from "../scripts/benchmark-agent.mjs";

test("live benchmark aggregates only reported usage and counts a repeat after a refusal once", () => {
  const events = [
    { type: "turn.completed", usage: { input_tokens: 40, cached_input_tokens: 12, output_tokens: 5 } },
    { type: "item.completed", item: { type: "agent_message", text: "working" } },
    { type: "item.completed", item: { type: "agent_message", text: "finished" } },
    { type: "turn.completed", usage: { input_tokens: 60, output_tokens: 8 } },
  ];
  assert.deepEqual(sessionEvents(events.map((event) => JSON.stringify(event)).join("\n")), {
    answer: "finished",
    tokens: { input: 100, output: 13 },
  });
  assert.equal(sessionEvents("no usage").tokens, null);
  assert.deepEqual(
    summarizeCalls([
      { name: "save_deck", failed: true },
      { name: "inspect_deck" },
      { name: "save_deck" },
      { name: "save_deck" },
    ]),
    { calls: 4, refusedCalls: 1, retries: 1 },
  );
});

test("live discovery and planning scores check installed answers and successful tool calls", async () => {
  const { name, required } = component("Gantt");
  const { template, slides } = plan("executive board budget");
  for (const [task, calls, result] of [
    [
      "discovery",
      [{ name: "search_library" }, { name: "component_reference", component: name }],
      { component: name, required },
    ],
    ["planning", [{ name: "plan_deck" }], { template: template.name, components: slides.map((s) => s.component) }],
  ]) {
    const valid = { calls, answer: JSON.stringify(result), saved: taskSource(task) };
    assert.ok((await scoreTask(task, valid)).correct);
    assert.ok(!(await scoreTask(task, { ...valid, answer: "{}" })).correct);
    assert.ok(!(await scoreTask(task, { ...valid, calls: [{ ...calls[0], failed: true }] })).correct);
  }
});

async function load(t, source) {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-agent-score-"));
  t.after(() => rm(dir, { force: true, recursive: true }));
  const path = join(dir, "deck.tsx");
  await writeFile(path, source);
  return new DeckSourceLoader().load(path);
}

test("live review requires an actual fix proposal, a correct response and no writes", async (t) => {
  const saved = taskSource("review");
  const source = await load(t, saved);
  const report = reviewDeck(await compilePresentation(source, { layout: "static", text: "heuristic" }), "fix", {
    source,
  });
  const [operation] = report.patches[0].operations;
  const answer = JSON.stringify({
    code: report.findings.find((f) => f.code === "a11y/missing-slide-title").code,
    targetId: operation.targetId,
    title: operation.props.title,
  });
  const calls = [{ name: "open_deck" }, { name: "review_deck", mode: "fix" }];
  assert.ok((await scoreTask("review", { calls, saved, answer })).correct);
  assert.ok(!(await scoreTask("review", { calls: [...calls, { name: "save_deck" }], saved, answer })).correct);
  assert.ok(!(await scoreTask("review", { calls, saved, answer: answer.replace("revenue", "profit") })).correct);
});

test("live editing requires both precise TSX writeback and named editable PowerPoint text", async (t) => {
  const original = taskSource("editing");
  const saved = original.replace('{"$10M"}', '{"$12M"}');
  const calls = ["edit_deck", "save_deck", "export_deck"].map((name) => ({ name }));
  const pptx = await toPptx(await load(t, saved), { layout: "static", text: "heuristic" });
  assert.ok((await scoreTask("editing", { calls, saved, pptx })).correct);
  assert.ok(!(await scoreTask("editing", { calls, saved: original, pptx })).correct);
  const stale = await toPptx(await load(t, original), { layout: "static", text: "heuristic" });
  assert.ok(!(await scoreTask("editing", { calls, saved, pptx: stale })).correct);
  assert.ok(!(await scoreTask("editing", { calls, saved, pptx: Buffer.from("bad archive") })).correct);
});
