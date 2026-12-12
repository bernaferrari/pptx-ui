import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import { compile } from "@pptx-ui/core";
import { createElement as h, Deck, Slide } from "@pptx-ui/core/jsx";
import { Funnel, WaterfallChart } from "pptx-ui/components";
import { StaticLayoutEngine, YogaLayoutEngine } from "pptx-ui/layout";
import { renderPptxBytes } from "pptx-ui/render-pptx";
import { HeuristicTextMeasurer } from "pptx-ui/text";

function build(element, layoutEngine = new StaticLayoutEngine(), compatibility = "portable") {
  const input = h(Deck, { id: "report", compatibility }, h(Slide, { id: "results", title: "Results" }, element));
  const { deck, diagnostics } = compile(input, { layoutEngine, textMeasurer: new HeuristicTextMeasurer() });
  assert.deepEqual(
    diagnostics.filter((d) => d.severity !== "info"),
    [],
  );
  const nodes = new Map();
  function visit(items) {
    for (const node of items) {
      nodes.set(node.id, node);
      visit(node.children);
    }
  }
  visit(deck.slides[0].nodes);
  return { deck, nodes };
}

const stages = [
  { id: "start", label: "Invited", value: 120 },
  { id: "active", label: "Active", value: 60 },
  { id: "done", label: "Done", value: 0 },
];
const changes = [
  { id: "lost", label: "Lost", value: -14 },
  { id: "new", label: "New", value: 6 },
];

test("funnel centers counts on one scale and retains zero labels", async () => {
  for (const engine of [new StaticLayoutEngine(), await YogaLayoutEngine.create()]) {
    const { nodes } = build(Funnel({ id: "members", stages }), engine);
    const first = nodes.get("members--stage-start--bar").frame;
    const second = nodes.get("members--stage-active--bar").frame;
    assert.ok(Math.abs(first.width - second.width * 2) < 0.01);
    assert.ok(Math.abs(first.x + first.width / 2 - second.x - second.width / 2) < 0.01);
    assert.equal(nodes.get("members--stage-done--value").text.text, "0");
    assert.ok(!nodes.has("members--stage-done--bar"));
  }
});

test("waterfall tracks signed changes through zero, including decimal totals", async () => {
  for (const engine of [new StaticLayoutEngine(), await YogaLayoutEngine.create()]) {
    const { nodes } = build(WaterfallChart({ id: "cash", start: 10, changes }), engine);
    assert.equal(nodes.get("cash--end--value").text.text, "2");
    assert.equal(nodes.get("cash--change-new--value").text.text, "+6");
    const lost = nodes.get("cash--change-lost--bar").frame;
    const earned = nodes.get("cash--change-new--bar").frame;
    assert.ok(Math.abs(lost.y + lost.height - earned.y - earned.height) < 0.01);
    const decimal = build(
      WaterfallChart({ id: "sales", start: 0.1, changes: [{ label: "Gain", value: 0.2 }] }),
      engine,
    );
    assert.equal(decimal.nodes.get("sales--end--value").text.text, "0.3");
    const flat = build(WaterfallChart({ id: "zero", start: 0, changes: [{ label: "No change", value: 0 }] }), engine);
    assert.equal(flat.nodes.get("zero--end--value").text.text, "0");
    assert.ok(!flat.nodes.has("zero--end--bar"));
  }
});

test("both profiles preserve editable native bars and labels", async () => {
  for (const compatibility of ["portable", "native"]) {
    for (const element of [Funnel({ id: "f", stages }), WaterfallChart({ id: "w", start: 10, changes })]) {
      const { deck } = build(element, new StaticLayoutEngine(), compatibility);
      const { bytes } = await renderPptxBytes(deck);
      const zip = await JSZip.loadAsync(bytes);
      const xml = await zip.file("ppt/slides/slide1.xml").async("string");
      assert.match(xml, /--bar"/u);
      assert.match(xml, /--label"/u);
      assert.doesNotMatch(xml, /<p:pic>/u);
    }
  }
});

test("reject invalid stage order, values, dimensions and duplicate item IDs", () => {
  assert.throws(() => Funnel({ id: "x", stages: [stages[1], stages[0]] }), /non-increasing/u);
  assert.throws(() => Funnel({ id: "x", stages: [stages[0], stages[0]] }), /unique/u);
  assert.throws(() => Funnel({ id: "x", stages: [] }), /budget/u);
  assert.throws(() => WaterfallChart({ id: "x", start: 0, changes, width: 12 }), /points/u);
  assert.throws(() => WaterfallChart({ id: "x", start: 0, changes: [{ label: "Extra", value: NaN }] }), /finite/u);
  assert.throws(() => WaterfallChart({ id: "x", start: Infinity, changes }), /finite/u);
  assert.throws(() => WaterfallChart({ id: "x", start: 0, changes, endLabel: " " }), /label/u);
});
