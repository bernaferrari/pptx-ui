import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import { compile } from "@pptx-ui/core";
import { createElement as h, Deck, Slide, Strong, Row } from "@pptx-ui/core/jsx";
import { Kpi, ProgressBar, Callout, Icon, Footnote } from "pptx-ui/components";
import { StaticLayoutEngine, YogaLayoutEngine } from "pptx-ui/layout";
import { renderPptxBytes } from "pptx-ui/render-pptx";
import { HeuristicTextMeasurer } from "pptx-ui/text";

const oneSlide = (children, compatibility = "portable") =>
  h(
    Deck,
    { id: "report", compatibility },
    h(Slide, { id: "results", title: "Results", style: { padding: 40, gap: 14 } }, ...children),
  );
function build(deck, layoutEngine = new StaticLayoutEngine()) {
  const result = compile(deck, { layoutEngine, textMeasurer: new HeuristicTextMeasurer() });
  assert.deepEqual(
    result.diagnostics.filter((d) => d.severity !== "info"),
    [],
  );
  const nodes = new Map();
  function visit(items) {
    for (const node of items) {
      nodes.set(node.id, node);
      visit(node.children);
    }
  }
  visit(result.deck.slides[0].nodes);
  return { deck: result.deck, nodes };
}
const report = () => [
  Kpi({ id: "sales", label: "Orders", value: 124, delta: 23.5, trend: [4, 6, 8, 9, 12.4] }),
  ProgressBar({ id: "work", label: "Completed", value: 3, max: 4 }),
  Callout({ id: "note", title: "Deadline", tone: "warning", children: ["Submit by ", h(Strong, {}, "Monday"), "."] }),
  Footnote({ id: "source", children: "Source: weekly counts." }),
];

test("indicators preserve editable labels, data and proportional geometry across engines", async () => {
  for (const engine of [new StaticLayoutEngine(), await YogaLayoutEngine.create()]) {
    const { nodes } = build(oneSlide(report()), engine);
    assert.equal(nodes.get("sales--value").text.text, "124");
    assert.equal(nodes.get("sales--delta").text.text, "+23.5%");
    assert.equal(nodes.get("sales--latest").shape.kind, "ellipse");
    assert.equal(nodes.get("work--value").text.text, "75%");
    assert.equal(nodes.get("work--fill").frame.width, nodes.get("work--track").frame.width * 0.75);
    assert.equal(nodes.get("note--title").text.text, "Deadline");
    assert.equal(nodes.get("note--body").text.text, "Submit by Monday.");
    assert.equal(nodes.get("source").role, "caption");
  }
});

test("both export profiles keep text and shapes native", async () => {
  for (const profile of ["native", "portable"]) {
    const { deck } = build(oneSlide(report(), profile));
    const { bytes } = await renderPptxBytes(deck);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file("ppt/slides/slide1.xml").async("string");
    for (const name of ["work--fill", "sales--segment-4", "sales--latest", "note--icon--ring", "source"])
      assert.ok(xml.includes(`name="${name}"`), name);
    assert.match(xml, /<a:t>\+23\.5%<\/a:t>/u);
    assert.doesNotMatch(xml, /<p:pic>/u);
  }
});

test("zero, complete, flat and signed values do not produce misleading indicators", () => {
  const { nodes } = build(
    oneSlide([
      ProgressBar({ id: "empty", value: 0 }),
      ProgressBar({ id: "done", value: 100 }),
      Kpi({ id: "flat", label: "Visits", value: 0, delta: 0, trend: [0, 0, 0] }),
      Kpi({ id: "down", label: "Balance", value: "€43", delta: -7, trend: [Number.MAX_VALUE, -Number.MAX_VALUE] }),
    ]),
  );
  assert.ok(!nodes.has("empty--fill"));
  assert.equal(nodes.get("done--fill").frame.width, nodes.get("done--track").frame.width);
  assert.equal(nodes.get("flat--delta").text.text, "0%");
  assert.equal(nodes.get("down--delta").text.text, "-7%");
  assert.equal(nodes.get("flat--segment-1").style.rotate, 0);
  assert.ok(Number.isFinite(nodes.get("down--segment-1").frame.width));
});

test("native icons stay inside their frame and every name is supported", () => {
  const names = [
    "arrow-up-right",
    "arrow-down-right",
    "arrow-right",
    "check",
    "plus",
    "minus",
    "x",
    "info",
    "alert",
    "bar-chart",
  ];
  const { nodes } = build(
    oneSlide([h(Row, { id: "icons", style: { gap: 12 } }, ...names.map((name) => Icon({ id: name, name, size: 32 })))]),
  );
  for (const name of names) {
    assert.equal(nodes.get(name).frame.width, 32);
    assert.equal(nodes.get(name + "--stroke-1").type, "shape");
  }
});

test("reject invalid data, unrecognized symbols and excessive content", () => {
  const kpi = { label: "Orders", value: 1 };
  for (const trend of [[], [1], [2, NaN], [0, Infinity], Array(33).fill(1)])
    assert.throws(() => Kpi({ ...kpi, trend }), /trend|budget/u);
  for (const value of [NaN, Infinity, -1, 101]) assert.throws(() => ProgressBar({ value }), /value/u);
  assert.throws(() => ProgressBar({ value: 0, max: 0 }), /max/u);
  assert.throws(() => Kpi({ ...kpi, delta: NaN }), /delta/u);
  assert.throws(() => Icon({ name: "constructor" }), /Unsupported Icon/u);
  assert.throws(() => Icon({ name: "info", size: 0 }), /size/u);
  assert.throws(() => Callout({ tone: "unknown", children: "Hello" }), /Unsupported Callout/u);
  assert.throws(() => Callout({ children: h(Strong, {}, "a".repeat(321)) }), /budget/u);
  assert.throws(() => Footnote({ children: " " }), /non-empty/u);
  assert.throws(() => Footnote({ children: "a".repeat(241) }), /budget/u);
});
