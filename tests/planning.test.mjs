import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import { Deck, Slide } from "@pptx-ui/core/jsx";
import { compilePresentation, toPptx } from "pptx-ui";
import { Timeline, Roadmap, ComparisonTable, Gantt } from "pptx-ui/components";

const milestones = [
  { id: "train", date: "March", title: "Train volunteers" },
  { id: "survey", date: "April", title: "Count birds", description: "Visit both river banks." },
];
const phases = [
  { id: "now", title: "Now", items: ["Find sites", "Recruit guides"] },
  { id: "next", title: "Next", items: ["Run surveys"] },
];
const schedule = {
  id: "plan",
  periods: ["Apr", "May", "Jun", "Jul"],
  tasks: [
    { id: "training", label: "Training", start: "Apr", end: "Apr" },
    { id: "count", label: "Count", start: "May", end: "Jul" },
  ],
};
const comparison = {
  id: "sites",
  columns: ["East", "West"],
  rows: [{ label: "Sightings", values: ["32", "18"] }],
  highlight: "West",
};

function example() {
  return Deck({
    id: "planning",
    children: [
      Timeline({ id: "dates", items: milestones, current: "survey" }),
      Roadmap({ id: "work", phases, current: "now" }),
      ComparisonTable(comparison),
      Gantt(schedule),
    ].map((children, i) => Slide({ id: "slide-" + i, title: "Field plan " + i, children })),
  });
}

for (const layout of ["static", "yoga"]) {
  test(`planning blocks keep editable IDs and inclusive task spans in ${layout}`, async () => {
    const { deck, diagnostics } = await compilePresentation(example(), { layout, text: "heuristic" });
    assert.deepEqual(
      diagnostics.filter((d) => d.severity !== "info"),
      [],
    );
    const nodes = new Map();
    function visit(node) {
      nodes.set(node.id, node);
      node.children.forEach(visit);
    }
    deck.slides.forEach((slide) => slide.nodes.forEach(visit));
    assert.equal(nodes.get("dates--milestone-survey--title").type, "text");
    assert.equal(nodes.get("work--phase-now--items").text.paragraphs.length, 2);
    const cells = nodes.get("sites").table.rows[0];
    assert.equal(cells[2].bold, true);
    assert.equal(cells[1].fill, undefined);
    const first = nodes.get("plan--period-1").frame;
    const last = nodes.get("plan--period-4").frame;
    const single = nodes.get("plan--task-training--bar").frame;
    const multi = nodes.get("plan--task-count--bar").frame;
    assert.equal(single.x, first.x);
    assert.equal(single.width, first.width);
    assert.equal(multi.x, first.x + first.width);
    assert.equal(multi.x + multi.width, last.x + last.width);
  });
}

test("planning exports native text, bullets, table cells and task bars", async () => {
  const zip = await JSZip.loadAsync(await toPptx(example(), { text: "heuristic" }));
  const xml = (i) => zip.file(`ppt/slides/slide${i}.xml`).async("string");
  assert.match(await xml(1), /<a:t>Count birds<\/a:t>/u);
  assert.match(await xml(2), /<a:buChar\b/u);
  assert.match(await xml(3), /<a:tbl>/u);
  assert.match(await xml(4), /name="plan--task-count--bar"/u);
  assert.equal(zip.file(/^ppt\/media\//u).length, 0);
});

test("planning rejects ambiguous IDs, missing selections, malformed ranges and excess content", () => {
  assert.throws(() => Timeline({ id: "dates", items: [milestones[0], milestones[0]] }), /unique/u);
  assert.throws(() => Timeline({ id: "dates", items: milestones, current: "unknown" }), /unknown/u);
  assert.throws(() => Roadmap({ id: "work", phases: [phases[0], { ...phases[1], items: [] }] }), /at least 1/u);
  assert.throws(() => Roadmap({ id: "work", phases: [phases[0], { ...phases[1], title: "x".repeat(25) }] }), /budget/u);
  assert.throws(
    () => ComparisonTable({ ...comparison, rows: [{ label: "Counts", values: ["32"] }] }),
    /needs 2 values/u,
  );
  assert.throws(() => ComparisonTable({ ...comparison, highlight: "North" }), /North/u);
  assert.throws(() => Gantt({ ...schedule, periods: ["Apr", "Apr"] }), /unique/u);
  for (const start of ["Dec", "Jun"])
    assert.throws(() => Gantt({ ...schedule, tasks: [{ ...schedule.tasks[0], start }] }), /valid period range/u);
});
