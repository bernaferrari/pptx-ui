import assert from "node:assert/strict";
import test from "node:test";
import { AuthoringError, compile } from "@pptx-ui/core";
import { Deck, Slide, Shape, Strong, Row, createElement } from "@pptx-ui/core/jsx";
import { AspectRatio, Center, Cluster, Eyebrow, Heading, Inset, Paragraph, Spacer, Split } from "pptx-ui/components";
import { StaticLayoutEngine, YogaLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";

function layout(engine, children) {
  const result = compile(
    Deck({
      id: "composition",
      children: Slide({ id: "example", title: "Layout", style: { padding: 0, gap: 0 }, children }),
    }),
    {
      layoutEngine: engine,
      textMeasurer: new HeuristicTextMeasurer(),
    },
  );
  assert.deepEqual(
    result.diagnostics.filter((d) => d.severity !== "info"),
    [],
  );
  return result.deck.slides[0].nodes;
}

const mark = (id) => Shape({ id, kind: "ellipse", fill: "#182839", style: { width: 20, height: 20 } });

for (const [name, engine] of [
  ["static", new StaticLayoutEngine()],
  ["yoga", await YogaLayoutEngine.create()],
]) {
  test(`${name} splits the usable width, keeps authored ids and honors the explicit gap`, () => {
    const [row] = layout(
      engine,
      Split({
        id: "comparison",
        ratio: "40:60",
        gap: 36,
        style: { gap: 20, height: 200 },
        children: [null, [mark("before"), false], mark("after")],
      }),
    );
    assert.equal(row.id, "comparison");
    assert.deepEqual(
      row.children.map((n) => [n.id, Number(n.frame.x.toFixed(4)), Number(n.frame.width.toFixed(4)), n.children[0].id]),
      [
        ["comparison--left", 0, 376, "before"],
        ["comparison--right", 396, 564, "after"],
      ],
    );
  });

  test(`${name} centers a fixed aspect frame and insets its row of native objects`, () => {
    const [center] = layout(
      engine,
      Center({
        id: "center",
        children: AspectRatio({
          id: "plate",
          ratio: "4:3",
          width: 360,
          style: { width: 320 },
          children: Inset({
            id: "legend",
            padding: [12, 16],
            children: Cluster({ id: "marks", gap: 10, children: [mark("first"), mark("second")] }),
          }),
        }),
      }),
    );
    const frame = center.children[0];
    assert.deepEqual(frame.frame, { x: 320, y: 150, width: 320, height: 240 });
    assert.deepEqual(
      frame.children[0].children[0].children.map((n) => [n.frame.x, n.frame.y]),
      [
        [336, 162],
        [366, 162],
      ],
    );
  });

  test(`${name} spacers work along both parent axes`, () => {
    const [row, space, below] = layout(engine, [
      Row({ id: "header", children: [mark("start"), createElement(Spacer, { id: "push" }), mark("end")] }),
      Spacer({ id: "space", size: 32 }),
      mark("below"),
    ]);
    assert.equal(row.children[2].frame.x, 940);
    assert.equal(space.frame.height, 32);
    assert.equal(below.frame.y, 52);
  });
}

test("role helpers keep inline runs, text properties and stable ids", () => {
  const nodes = layout(new StaticLayoutEngine(), [
    Eyebrow({ id: "section", children: "Spring" }),
    Heading({ id: "heading", children: "First arrivals" }),
    Paragraph({ id: "copy", style: { fontSize: 21 }, children: ["We saw ", Strong({ children: "32" }), " swifts."] }),
  ]);
  assert.deepEqual(
    nodes.map((n) => [n.id, n.type, n.role]),
    [
      ["section", "text", "label"],
      ["heading", "text", "heading"],
      ["copy", "text", "body"],
    ],
  );
  assert.equal(nodes[2].text.fontSize, 21);
  assert.equal(nodes[2].text.text, "We saw 32 swifts.");
  assert.ok(nodes[2].text.paragraphs[0].runs.some((run) => run.text === "32" && run.fontWeight === 700));
});

test("invalid composition props fail at the owning element", () => {
  for (const [component, props] of [
    [Split, { children: [mark("only")] }],
    [Split, { children: [mark("one"), mark("two"), mark("three")] }],
    [Split, { ratio: "0:1", children: [mark("one"), mark("two")] }],
    [Split, { ratio: "40:60:20" }],
    [Split, { gap: -1 }],
    [Cluster, { gap: NaN }],
    [Inset, { padding: [2, -1] }],
    [Inset, { padding: [8, 8, 8] }],
    [Spacer, { children: mark("unexpected") }],
    [Spacer, { size: Infinity }],
    [AspectRatio, { width: 100, ratio: 0 }],
    [AspectRatio, { width: "50%" }],
    [AspectRatio, { width: 100, style: { height: 0 } }],
    [Heading, { role: "title" }],
  ]) {
    assert.throws(
      () => component({ id: "target", ...props }),
      (error) => error instanceof AuthoringError && error.nodeId === "target" && error.element === component.name,
    );
  }
});
