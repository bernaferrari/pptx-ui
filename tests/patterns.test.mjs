import test from "node:test";
import assert from "node:assert/strict";
import { compile } from "@pptx-ui/core";
import { createElement as h, Deck, Strong, Text } from "@pptx-ui/core/jsx";
import {
  AgendaSlide,
  BulletsSlide,
  ComparisonSlide,
  ImageTextSlide,
  QuoteSlide,
  SectionSlide,
  TitleSlide,
  TwoColumnSlide,
} from "pptx-ui/components";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";

const build = (...slides) =>
  compile(h(Deck, { id: "patterns" }, ...slides), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  });

function ids(result) {
  const found = new Set();
  const visit = (nodes) => {
    for (const node of nodes) {
      found.add(node.id);
      visit(node.children ?? []);
    }
  };
  for (const slide of result.deck.slides) {
    found.add(slide.id);
    visit(slide.nodes);
  }
  return found;
}

const image = {
  src: "data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='4' height='3'/>",
  alt: "A blank test image",
};

test("every pattern compiles cleanly with stable editable ids", () => {
  const result = build(
    TitleSlide({
      id: "cover",
      title: "Covered benches paid off",
      subtitle: "One season, twelve houses.",
      eyebrow: "OPS",
      byline: "Nov 2026",
    }),
    AgendaSlide({ id: "agenda", items: ["Yield", "Cost", "Decision"], current: 1 }),
    SectionSlide({ id: "part-1", number: "01", title: "Yield", description: "Three mixes, two bench types." }),
    BulletsSlide({
      id: "findings",
      title: "Every mix grew faster",
      items: [
        "Meadow +30%",
        { id: "upland", content: ["Upland ", Strong({ children: "+31%" })] },
        { level: 1, content: "Frost took 9%" },
      ],
    }),
    TwoColumnSlide({
      id: "cost",
      title: "Covers pay back in one season",
      leftHeading: "Numbers",
      left: "Cover $180, labor $45, seedlings saved $260.",
      right: Text({ id: "cost-note", children: "Frames last five seasons." }),
    }),
    ImageTextSlide({ id: "site", title: "Rows run east to west", image, body: ["South-facing", "Vents at 24 °C"] }),
    ComparisonSlide({
      id: "choice",
      title: "Build beats buy",
      left: { title: "Buy", items: ["$240", "Six weeks"] },
      right: { title: "Build", tone: "success", items: ["$180", "Two weeks"] },
      verdict: "Build in house.",
    }),
    QuoteSlide({ id: "quote", quote: "We stopped losing seedlings.", author: "Ana Ruiz", role: "Head grower" }),
  );
  assert.deepEqual(
    result.diagnostics.filter((diagnostic) => diagnostic.severity !== "info"),
    [],
  );
  const present = ids(result);
  for (const id of [
    "cover--title",
    "cover--subtitle",
    "agenda--item-2",
    "part-1--title",
    "findings--items",
    "cost--left-body",
    "cost-note",
    "site--image",
    "site--items",
    "choice--left-items",
    "choice--verdict",
    "quote--quote",
    "quote--author",
  ]) {
    assert.ok(present.has(id), `expected ${id}`);
  }
  const findings = result.deck.slides[3].nodes.flatMap(function all(node) {
    return [node, ...(node.children ?? []).flatMap(all)];
  });
  const list = findings.find((node) => node.id === "findings--items");
  assert.deepEqual(
    list.text.paragraphs.map((paragraph) => paragraph.list.level),
    [0, 0, 1],
  );
  assert.equal(list.text.paragraphs[1].runs[1].fontWeight, 700);
});

test("patterns enforce their content budgets and validate inputs", () => {
  assert.throws(
    () => BulletsSlide({ id: "b", title: "Too many", items: Array.from({ length: 8 }, (_, i) => `Item ${i}`) }),
    /BulletsSlide content budget exceeded/u,
  );
  assert.throws(
    () => BulletsSlide({ id: "b", title: "Long item", items: ["x".repeat(141)] }),
    /item 1 contains 141 characters/u,
  );
  assert.throws(() => AgendaSlide({ id: "a", items: ["One", "Two"], current: 2 }), /current must be an index/u);
  assert.throws(
    () => TwoColumnSlide({ id: "t", title: "Split", left: "a", right: "b", split: 0.9 }),
    /between 0.25 and 0.75/u,
  );
  assert.throws(
    () =>
      BulletsSlide({
        id: "b",
        title: "Ids",
        items: [
          { id: "x", content: "a" },
          { id: "x", content: "b" },
        ],
      }),
    /must be unique/u,
  );
  assert.throws(
    () =>
      ComparisonSlide({
        id: "c",
        title: "Sides",
        left: { title: "A", items: [] },
        right: { title: "B", items: ["b"] },
      }),
    /ComparisonSlide content budget exceeded/u,
  );
});
