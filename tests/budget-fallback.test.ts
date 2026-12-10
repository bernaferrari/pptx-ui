import test from "node:test";
import assert from "node:assert/strict";
import { compile, type RawElement } from "@pptx-ui/core";
import { Deck, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import {
  MetricGridSlide,
  PipelineSlide,
  chooseByBudget,
  splitItems,
  type MetricGridSlideProps,
} from "pptx-ui/components";

const options = { layoutEngine: new StaticLayoutEngine(), textMeasurer: new HeuristicTextMeasurer() };

function metrics(count: number): MetricGridSlideProps["metrics"] {
  return Array.from({ length: count }, (_, index) => ({
    id: `m${index + 1}`,
    value: `${index + 1}0%`,
    label: `Metric ${index + 1}`,
  }));
}

const slides = (value: unknown): RawElement[] => (Array.isArray(value) ? value : [value]) as RawElement[];

test("splitItems makes the fewest balanced chunks that respect min and max", () => {
  assert.equal(splitItems([1, 2, 3], { max: 4 }), undefined);
  assert.deepEqual(
    splitItems([1, 2, 3, 4, 5, 6, 7], { min: 2, max: 4 })?.map((chunk) => chunk.length),
    [4, 3],
  );
  assert.deepEqual(
    splitItems([1, 2, 3, 4, 5, 6, 7, 8, 9], { min: 2, max: 4 })?.map((chunk) => chunk.length),
    [3, 3, 3],
  );
  // Five steps into parts of at least three cannot work: 3 + 2.
  assert.equal(splitItems([1, 2, 3, 4, 5], { min: 3, max: 4 }), undefined);
});

test("over budget still throws by default and names the way out", () => {
  assert.throws(
    () => MetricGridSlide({ id: "kpis", eyebrow: "Q3", title: "Quarter", metrics: metrics(6) }),
    /at most 4 items[\s\S]*overBudget="split"/u,
  );
});

test("split spreads items over slides with unique ids and titles, and the deck compiles clean", () => {
  const result = slides(
    MetricGridSlide({
      id: "kpis",
      eyebrow: "Q3",
      title: "Quarter at a glance",
      metrics: metrics(7),
      overBudget: "split",
    }),
  );
  assert.deepEqual(
    result.map((slide) => [slide.props.id, slide.props.title]),
    [
      ["kpis", "Quarter at a glance"],
      ["kpis--part-2", "Quarter at a glance (2 of 2)"],
    ],
  );
  const compiled = compile(Deck({ id: "split-deck", children: result }), options);
  assert.equal(compiled.deck.slides.length, 2);
  assert.deepEqual(
    compiled.diagnostics.filter((item) => item.severity !== "info").map((item) => item.code),
    [],
  );
  const ids = JSON.stringify(compiled.deck);
  for (let index = 1; index <= 7; index += 1) assert.match(ids, new RegExp(`--metric-m${index}"`, "u"));
});

test("split cannot fix text over budget; a fallback can", () => {
  const longTitle = "This title keeps going well past the thirteen words a metric grid can hold on one slide";
  assert.throws(
    () => MetricGridSlide({ id: "kpis", eyebrow: "Q3", title: longTitle, metrics: metrics(3), overBudget: "split" }),
    /title contains[\s\S]*fallback/u,
  );
  const result = MetricGridSlide({
    id: "kpis",
    eyebrow: "Q3",
    title: longTitle,
    metrics: metrics(3),
    fallback: (issues) =>
      Slide({
        id: "kpis",
        title: "Quarter",
        children: [
          Text({ id: "kpis--title", role: "title", children: longTitle }),
          Text({ id: "kpis--why", children: issues.map((issue) => issue.field).join(",") }),
        ],
      }),
  }) as RawElement;
  assert.equal(result.props.id, "kpis");
  // Both the character and the word budget for the title are reported.
  assert.deepEqual((result.children[1] as RawElement).children, ["title,title"]);
});

test("a fallback is used when split cannot produce valid parts", () => {
  const steps = Array.from({ length: 5 }, (_, index) => ({
    number: index + 1,
    title: `Step ${index + 1}`,
    description: "Do it",
  }));
  const result = PipelineSlide({
    id: "flow",
    eyebrow: "Process",
    title: "How it ships",
    steps,
    overBudget: "split",
    fallback: () =>
      Slide({
        id: "flow",
        title: "How it ships",
        children: Table({ id: "flow--table", rows: steps.map((step) => [step.title, step.description]) }),
      }),
  }) as RawElement;
  assert.equal((result.children[0] as RawElement).type, "table");
});

test("chooseByBudget renders the first pattern the content fits", () => {
  const content = { title: "Short", itemCount: 6 };
  const chosen = chooseByBudget(content, [
    { name: "grid", budget: { items: { max: 4 } }, render: () => "grid" },
    { name: "table", budget: { items: { max: 12 } }, render: () => "table" },
  ]);
  assert.equal(chosen, "table");
  assert.throws(
    () => chooseByBudget({ itemCount: 20 }, [{ name: "grid", budget: { items: { max: 4 } }, render: () => "grid" }]),
    /No pattern fits[\s\S]*grid: Expected at most 4 items/u,
  );
});
