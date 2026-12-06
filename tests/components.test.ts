import test from "node:test";
import assert from "node:assert/strict";
import { toDeckSpec } from "@pptx-ui/core";
import { Deck } from "@pptx-ui/core/jsx";
import { MetricGridSlide, SlideFooter, SlideHeader } from "pptx-ui/components";

function metricSlide(metrics: Parameters<typeof MetricGridSlide>[0]["metrics"]) {
  return MetricGridSlide({
    id: "metrics",
    eyebrow: "RESULTS",
    title: "Stable identities survive visual rearrangement.",
    description: "Every editable leaf is addressable.",
    page: "01 / 01",
    metrics,
    footer: { left: "Finance committee", right: "Draft" },
  });
}

const metrics = [
  { id: "revenue", value: "$4.2M", label: "revenue", detail: "Up 18%." },
  { id: "retention", value: "96%", label: "retention", detail: "Enterprise cohort." },
];

test("addressable header, footer, and metric leaves use deterministic explicit ids", () => {
  const document = toDeckSpec(Deck({ id: "deck", layout: "wide", children: metricSlide(metrics) }));
  const ids = new Set(Object.keys(document.structure.nodes));
  for (const id of [
    "metrics--header",
    "metrics--header--eyebrow",
    "metrics--header--page",
    "metrics--header--title",
    "metrics--header--description",
    "metrics--metric-revenue",
    "metrics--metric-revenue--accent",
    "metrics--metric-revenue--value",
    "metrics--metric-revenue--label",
    "metrics--metric-revenue--detail",
    "metrics--footer",
    "metrics--footer--left",
    "metrics--footer--right",
  ])
    assert.ok(ids.has(id), `missing explicit component id ${id}`);
});

test("metric identity is input-owned and reorder-safe", () => {
  const first = toDeckSpec(Deck({ id: "deck", layout: "wide", children: metricSlide(metrics) }));
  const second = toDeckSpec(Deck({ id: "deck", layout: "wide", children: metricSlide([...metrics].reverse()) }));
  const contentIds = (document: ReturnType<typeof toDeckSpec>) =>
    Object.keys(document.structure.nodes)
      .filter((id) => id.startsWith("metrics--metric-"))
      .sort();
  assert.deepEqual(contentIds(first), contentIds(second));
});

test("MetricGridSlide rejects missing, unsafe, and duplicate metric ids", () => {
  assert.throws(
    () =>
      metricSlide([
        { id: "", value: "1", label: "one" },
        { id: "two", value: "2", label: "two" },
      ]),
    /non-empty stable segment/u,
  );
  assert.throws(
    () =>
      metricSlide([
        { id: "not safe", value: "1", label: "one" },
        { id: "two", value: "2", label: "two" },
      ]),
    /non-empty stable segment/u,
  );
  assert.throws(
    () =>
      metricSlide([
        { id: "same", value: "1", label: "one" },
        { id: "same", value: "2", label: "two" },
      ]),
    /must be unique.*duplicate "same"/u,
  );
});

test("addressable primitives require region ids at the TypeScript API and derive leaf ids at runtime", () => {
  const header = SlideHeader({ id: "hero--header", eyebrow: "INTRO", title: "Hello", description: "World", page: "1" });
  const footer = SlideFooter({ id: "hero--footer", left: "Left", right: "Right" });
  assert.equal(header.props.id, "hero--header");
  assert.equal(footer.props.id, "hero--footer");
});

test("slide patterns draw no footer unless one is passed", () => {
  const document = toDeckSpec(
    Deck({
      id: "deck",
      layout: "wide",
      children: MetricGridSlide({
        id: "plain",
        eyebrow: "RESULTS",
        title: "No footer by default.",
        metrics,
      }),
    }),
  );
  const ids = Object.keys(document.structure.nodes);
  assert.equal(
    ids.some((id) => id.startsWith("plain--footer")),
    false,
  );
  const text = JSON.stringify(document);
  assert.doesNotMatch(text, /PPTX UI|Components enforce/u);
});
