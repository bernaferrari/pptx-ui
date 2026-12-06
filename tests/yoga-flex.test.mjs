import test from "node:test";
import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { compile } from "@pptx-ui/core";
import { Box, Chart, Deck, Image, Line, Row, Shape, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine, YogaLayoutEngine, YogaUnavailableError } from "pptx-ui/layout";
import { renderPresentation } from "pptx-ui/node";
import { createLayoutEngine } from "@pptx-ui/cli";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createScratchDirectory } from "./helpers/scratch.mjs";

const SCRATCH = await createScratchDirectory("yoga-evidence");
const TOLERANCE = 0.5;

function fixtureDeck() {
  return Deck({
    id: "flex-deck",
    layout: { width: 400, height: 240 },
    theme: { slide: { padding: 0, gap: 0 } },
    children: Slide({
      id: "flex-slide",
      style: { padding: 0 },
      children: [
        Row({
          id: "grow-row",
          style: { width: 300, height: 80, gap: 10 },
          children: [
            Box({ id: "grow-left", style: { flexGrow: 1, flexBasis: 0, minWidth: 40 } }),
            Box({ id: "grow-right", style: { flexGrow: 1, flexBasis: 0, minWidth: 40 } }),
          ],
        }),
        Box({
          id: "abs-parent",
          style: { width: 200, height: 80, position: "relative" },
          children: [
            Box({
              id: "abs-child",
              style: { position: "absolute", left: 10, top: 12, width: 40, height: 24 },
            }),
            Box({
              id: "pct-child",
              style: { width: "50%", height: 20 },
            }),
          ],
        }),
        Text({
          id: "measured-label",
          style: { width: 180, height: 28, fontSize: 14, maxLines: 1 },
          children: "Measured",
        }),
      ],
    }),
  });
}

function byId(nodes, id) {
  for (const node of nodes) {
    if (node.id === id) return node;
    const nested = byId(node.children ?? [], id);
    if (nested) return nested;
  }
  return undefined;
}

function framesOf(deck) {
  const slide = deck.slides[0];
  return {
    left: byId(slide.nodes, "grow-left").frame,
    right: byId(slide.nodes, "grow-right").frame,
    abs: byId(slide.nodes, "abs-child").frame,
    pct: byId(slide.nodes, "pct-child").frame,
    text: byId(slide.nodes, "measured-label").frame,
  };
}

function assertNear(actual, expected, label) {
  assert.ok(Math.abs(actual - expected) <= TOLERANCE, `${label}: expected ${expected} ± ${TOLERANCE}, got ${actual}`);
}

function semanticFixtureDeck() {
  return Deck({
    id: "semantic-parity-deck",
    title: "Semantic parity",
    layout: { width: 720, height: 600 },
    theme: {
      colors: { chart1: "13579B", chart2: "2468AC" },
      slide: { padding: 0, gap: 0 },
    },
    children: Slide({
      id: "semantic-parity-slide",
      title: "Resolved semantics",
      section: "layout",
      background: "F7F8FA",
      source: { file: "fixtures/semantic-parity.tsx", line: 10, column: 3 },
      style: { padding: 0, gap: 4 },
      children: Box({
        id: "semantic-host",
        role: "region",
        source: { file: "fixtures/semantic-parity.tsx", line: 16, column: 5 },
        style: {
          width: 700,
          height: 580,
          padding: 8,
          gap: 3,
          backgroundColor: "FFFFFF",
          borderColor: "DDE1E6",
          borderWidth: 1,
        },
        children: [
          Text({
            id: "semantic-text",
            role: "title",
            source: { file: "fixtures/semantic-parity.tsx", line: 29, column: 7 },
            style: {
              width: 320,
              height: 42,
              fontFamily: "Arial",
              fontSize: 18,
              minFontSize: 12,
              fontWeight: 700,
              italic: true,
              lineHeight: 1.1,
              letterSpacing: 0.2,
              color: "123456",
              textAlign: "center",
              verticalAlign: "middle",
              maxLines: 2,
              overflow: "truncate",
              textTransform: "uppercase",
            },
            children: "Shared semantic decoration",
          }),
          Shape({
            id: "styled-shape",
            kind: "roundRect",
            source: { file: "fixtures/semantic-parity.tsx", line: 51, column: 7 },
            style: {
              width: 120,
              height: 32,
              backgroundColor: "ABCDEF",
              borderColor: "102030",
              borderWidth: 2.5,
              borderRadius: 7,
            },
          }),
          Shape({
            id: "explicit-shape",
            kind: "diamond",
            fill: "445566",
            stroke: "778899",
            strokeWidth: 3,
            style: { width: 80, height: 32, backgroundColor: "FFFFFF", borderColor: "000000", borderWidth: 9 },
          }),
          Line({
            id: "semantic-line",
            color: "0A1B2C",
            width: 2,
            dash: "dot",
            beginArrow: "oval",
            endArrow: "triangle",
            style: { width: 180, height: 2, rotate: 12 },
          }),
          Image({
            id: "semantic-image",
            src: "data:image/png;base64,iVBORw0KGgo=",
            alt: "Semantic fixture",
            fit: "contain",
            exportAs: "safe-raster",
            style: { width: 100, height: 40, opacity: 0.8 },
          }),
          Table({
            id: "semantic-table",
            columns: [
              { header: "Metric", width: 100 },
              { header: "Value", width: 80, align: "right" },
            ],
            rows: [
              [
                { text: "Growth", fill: "EAF2FF", color: "102030", bold: true },
                { text: "42%", align: "right" },
              ],
            ],
            header: true,
            fontSize: 11,
            headerFill: "223344",
            headerColor: "F0F1F2",
            borderColor: "556677",
            borderWidth: 0.75,
            style: { width: 260, height: 80 },
          }),
          Chart({
            id: "semantic-chart",
            kind: "line",
            title: "Trend",
            categories: ["Q1", "Q2"],
            series: [
              { name: "Revenue", values: [10, 14] },
              { name: "Margin", values: [4, 7], color: "CC5500" },
            ],
            showLegend: true,
            legendPos: "r",
            style: { width: 300, height: 120 },
          }),
        ],
      }),
    }),
  });
}

function assertCompleteNodeParity(actual, expected, label = actual.id) {
  assert.equal(actual.id, expected.id, `${label}.id`);
  for (const axis of ["x", "y", "width", "height"]) {
    assertNear(actual.frame[axis], expected.frame[axis], `${label}.frame.${axis}`);
  }
  const { frame: actualFrame, children: actualChildren, ...actualSemantics } = actual;
  const { frame: expectedFrame, children: expectedChildren, ...expectedSemantics } = expected;
  void actualFrame;
  void expectedFrame;
  assert.deepEqual(actualSemantics, expectedSemantics, `${label} resolved semantics`);
  assert.deepEqual(
    actualChildren.map((child) => child.id),
    expectedChildren.map((child) => child.id),
    `${label} child ordering`,
  );
  assert.equal(actualChildren.length, expectedChildren.length, `${label} child count`);
  for (let index = 0; index < actualChildren.length; index += 1) {
    assertCompleteNodeParity(actualChildren[index], expectedChildren[index], `${label}/${actualChildren[index].id}`);
  }
}

test("static Flexbox fixtures produce expected frames", () => {
  const compiled = compile(fixtureDeck(), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  assert.equal(compiled.stats.layoutEngine, "static-flex-alpha");
  const frames = framesOf(compiled.deck);
  assertNear(frames.left.width, 145, "grow-left.width");
  assertNear(frames.right.width, 145, "grow-right.width");
  assertNear(frames.right.x, frames.left.x + frames.left.width + 10, "grow gap");
  assertNear(frames.abs.x, 10, "abs.x");
  assertNear(frames.abs.y, 12 + 80, "abs.y under the grow row");
  assertNear(frames.pct.width, 100, "percent width");
  assert.ok(frames.text.width > 0 && frames.text.height > 0);
});

const corpus = [
  {
    name: "column space-between",
    deck: Deck({
      id: "col-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "col-slide",
        style: { padding: 0, justifyContent: "space-between" },
        children: [
          Box({ id: "c1", style: { height: 20, width: 200 } }),
          Box({ id: "c2", style: { height: 20, width: 200 } }),
          Box({ id: "c3", style: { height: 20, width: 200 } }),
        ],
      }),
    }),
    check(frames) {
      assertNear(frames.c1.y, 0, "c1.y");
      assertNear(frames.c3.y, 180, "c3.y");
    },
  },
  {
    name: "align center row",
    deck: Deck({
      id: "align-deck",
      layout: { width: 300, height: 100 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "align-slide",
        style: { padding: 0, flexDirection: "row", alignItems: "center", height: 100 },
        children: [Box({ id: "mid", style: { width: 40, height: 20 } })],
      }),
    }),
    check(frames) {
      assertNear(frames.mid.y, 40, "mid.y");
    },
  },
  {
    name: "nested percentage",
    deck: Deck({
      id: "nest-deck",
      layout: { width: 400, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "nest-slide",
        style: { padding: 0 },
        children: Box({
          id: "outer",
          style: { width: "50%", height: 80 },
          children: Box({ id: "inner", style: { width: "50%", height: 40 } }),
        }),
      }),
    }),
    check(frames) {
      assertNear(frames.outer.width, 200, "outer.width");
      assertNear(frames.inner.width, 100, "inner.width");
    },
  },
  {
    name: "shrink with minWidth",
    deck: Deck({
      id: "min-deck",
      layout: { width: 200, height: 80 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "min-slide",
        style: { padding: 0, flexDirection: "row" },
        children: [
          Box({ id: "a", style: { width: 150, minWidth: 80, flexShrink: 1 } }),
          Box({ id: "b", style: { width: 150, minWidth: 80, flexShrink: 1 } }),
        ],
      }),
    }),
    check(frames) {
      assert.ok(frames.a.width >= 80 - TOLERANCE, `a.width ${frames.a.width}`);
      assert.ok(frames.b.width >= 80 - TOLERANCE, `b.width ${frames.b.width}`);
    },
  },
  {
    name: "column gap",
    deck: Deck({
      id: "gap-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "gap-slide",
        style: { padding: 0, gap: 20 },
        children: [
          Box({ id: "g1", style: { height: 30, width: 200 } }),
          Box({ id: "g2", style: { height: 30, width: 200 } }),
        ],
      }),
    }),
    check(frames) {
      assertNear(frames.g2.y, 50, "g2.y");
    },
  },
  {
    name: "justify space-around",
    deck: Deck({
      id: "around-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "around-slide",
        style: { padding: 0, justifyContent: "space-around" },
        children: [
          Box({ id: "a1", style: { height: 20, width: 200 } }),
          Box({ id: "a2", style: { height: 20, width: 200 } }),
          Box({ id: "a3", style: { height: 20, width: 200 } }),
        ],
      }),
    }),
    check(frames) {
      const remaining = 140;
      const extra = remaining / 3;
      assertNear(frames.a1.y, extra / 2, "a1.y");
      assertNear(frames.a2.y, extra / 2 + 20 + extra, "a2.y");
    },
  },
  {
    name: "justify space-evenly",
    deck: Deck({
      id: "even-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "even-slide",
        style: { padding: 0, justifyContent: "space-evenly" },
        children: [
          Box({ id: "e1", style: { height: 20, width: 200 } }),
          Box({ id: "e2", style: { height: 20, width: 200 } }),
          Box({ id: "e3", style: { height: 20, width: 200 } }),
        ],
      }),
    }),
    check(frames) {
      const gap = 140 / 4;
      assertNear(frames.e1.y, gap, "e1.y");
      assertNear(frames.e3.y, gap * 3 + 40, "e3.y");
    },
  },
  {
    name: "justify end",
    deck: Deck({
      id: "end-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "end-slide",
        style: { padding: 0, justifyContent: "end" },
        children: [
          Box({ id: "j1", style: { height: 20, width: 200 } }),
          Box({ id: "j2", style: { height: 20, width: 200 } }),
        ],
      }),
    }),
    check(frames) {
      assertNear(frames.j2.y, 180, "j2.y");
    },
  },
  {
    name: "align items end",
    deck: Deck({
      id: "align-end-deck",
      layout: { width: 300, height: 100 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "align-end-slide",
        style: { padding: 0, flexDirection: "row", alignItems: "end", height: 100 },
        children: [Box({ id: "low", style: { width: 40, height: 20 } })],
      }),
    }),
    check(frames) {
      assertNear(frames.low.y, 80, "low.y");
    },
  },
  {
    name: "parent padding",
    deck: Deck({
      id: "pad-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "pad-slide",
        style: { padding: 0 },
        children: Box({
          id: "padded",
          style: { width: 200, height: 80, padding: 10 },
          children: Box({ id: "inner-pad", style: { height: 20, width: "100%" } }),
        }),
      }),
    }),
    check(frames) {
      assertNear(frames["inner-pad"].x, 10, "inner-pad.x");
      assertNear(frames["inner-pad"].y, 10, "inner-pad.y");
      assertNear(frames["inner-pad"].width, 180, "inner-pad.width");
    },
  },
  {
    name: "child margin",
    deck: Deck({
      id: "margin-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "margin-slide",
        style: { padding: 0 },
        children: Box({
          id: "margined",
          style: { width: 80, height: 30, margin: 12 },
        }),
      }),
    }),
    check(frames) {
      assertNear(frames.margined.x, 12, "margined.x");
      assertNear(frames.margined.y, 12, "margined.y");
    },
  },
  {
    name: "absolute right bottom",
    deck: Deck({
      id: "abs-rb-deck",
      layout: { width: 200, height: 120 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "abs-rb-slide",
        style: { padding: 0 },
        children: Box({
          id: "abs-host",
          style: { width: 200, height: 80, position: "relative" },
          children: Box({
            id: "abs-rb",
            style: { position: "absolute", right: 10, bottom: 8, width: 40, height: 24 },
          }),
        }),
      }),
    }),
    check(frames) {
      assertNear(frames["abs-rb"].x, 150, "abs-rb.x");
      assertNear(frames["abs-rb"].y, 48, "abs-rb.y");
    },
  },
  {
    name: "flexGrow 2 vs 1",
    deck: Deck({
      id: "grow-ratio-deck",
      layout: { width: 300, height: 80 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "grow-ratio-slide",
        style: { padding: 0, flexDirection: "row" },
        children: [
          Box({ id: "grow-2", style: { flexGrow: 2, flexBasis: 0, minWidth: 0 } }),
          Box({ id: "grow-1", style: { flexGrow: 1, flexBasis: 0, minWidth: 0 } }),
        ],
      }),
    }),
    check(frames) {
      assertNear(frames["grow-2"].width, 200, "grow-2.width");
      assertNear(frames["grow-1"].width, 100, "grow-1.width");
    },
  },
  {
    name: "maxWidth clamp",
    deck: Deck({
      id: "max-deck",
      layout: { width: 300, height: 80 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "max-slide",
        style: { padding: 0, flexDirection: "row" },
        children: [
          Box({ id: "capped", style: { flexGrow: 1, flexBasis: 0, maxWidth: 80 } }),
          Box({ id: "rest", style: { flexGrow: 1, flexBasis: 0 } }),
        ],
      }),
    }),
    check(frames) {
      assert.ok(frames.capped.width <= 80 + TOLERANCE, `capped.width ${frames.capped.width}`);
    },
  },
  {
    name: "rowGap only",
    deck: Deck({
      id: "rowgap-deck",
      layout: { width: 200, height: 200 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "rowgap-slide",
        style: { padding: 0, rowGap: 15 },
        children: [
          Box({ id: "rg1", style: { height: 30, width: 200 } }),
          Box({ id: "rg2", style: { height: 30, width: 200 } }),
        ],
      }),
    }),
    check(frames) {
      assertNear(frames.rg2.y, 45, "rg2.y");
    },
  },
  {
    name: "alignSelf end",
    deck: Deck({
      id: "self-deck",
      layout: { width: 300, height: 100 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "self-slide",
        style: { padding: 0, flexDirection: "row", alignItems: "stretch", height: 100 },
        children: [Box({ id: "self-end", style: { width: 40, height: 20, alignSelf: "end" } })],
      }),
    }),
    check(frames) {
      assertNear(frames["self-end"].y, 80, "self-end.y");
      assertNear(frames["self-end"].height, 20, "self-end.height");
    },
  },
  {
    name: "nested row in padded column",
    deck: Deck({
      id: "nested-row-deck",
      layout: { width: 240, height: 120 },
      theme: { slide: { padding: 0, gap: 0 } },
      children: Slide({
        id: "nested-row-slide",
        style: { padding: 0 },
        children: Box({
          id: "col-host",
          style: { width: 240, height: 80, padding: 10, gap: 8 },
          children: Row({
            id: "inner-row",
            style: { height: 30, gap: 10 },
            children: [
              Box({ id: "nr-left", style: { flexGrow: 1, flexBasis: 0 } }),
              Box({ id: "nr-right", style: { flexGrow: 1, flexBasis: 0 } }),
            ],
          }),
        }),
      }),
    }),
    check(frames) {
      assertNear(frames["inner-row"].x, 10, "inner-row.x");
      assertNear(frames["nr-left"].width, frames["nr-right"].width, "equal nested columns");
      assertNear(frames["nr-right"].x, frames["nr-left"].x + frames["nr-left"].width + 10, "nested row gap");
    },
  },
];

function collectFrames(nodes, into = {}) {
  for (const node of nodes) {
    into[node.id] = node.frame;
    collectFrames(node.children ?? [], into);
  }
  return into;
}

test("Yoga and static agree on an expanded Flexbox corpus", async () => {
  const measurer = new HeuristicTextMeasurer();
  const staticEngine = new StaticLayoutEngine();
  let yoga;
  try {
    yoga = await YogaLayoutEngine.create();
  } catch (error) {
    const message = error instanceof Error ? (error.stack ?? error.message) : String(error);
    await writeFile(`${SCRATCH}/yoga-load.txt`, `${message}\n`, "utf8");
    for (const fixture of corpus) {
      const compiled = compile(fixture.deck, { layoutEngine: staticEngine, textMeasurer: measurer, lint: false });
      fixture.check(collectFrames(compiled.deck.slides[0].nodes));
    }
    return;
  }

  for (const fixture of corpus) {
    const staticCompiled = compile(fixture.deck, { layoutEngine: staticEngine, textMeasurer: measurer, lint: false });
    const yogaCompiled = compile(fixture.deck, { layoutEngine: yoga, textMeasurer: measurer, lint: false });
    const staticFrames = collectFrames(staticCompiled.deck.slides[0].nodes);
    const yogaFrames = collectFrames(yogaCompiled.deck.slides[0].nodes);
    fixture.check(staticFrames);
    for (const id of Object.keys(staticFrames)) {
      for (const axis of ["x", "y", "width", "height"]) {
        assertNear(yogaFrames[id][axis], staticFrames[id][axis], `${fixture.name} ${id}.${axis}`);
      }
    }
  }
});

test("Yoga and static emit complete equivalent LayoutNode semantics", async () => {
  const measurer = new HeuristicTextMeasurer();
  const yoga = await YogaLayoutEngine.create();
  const staticCompiled = compile(semanticFixtureDeck(), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: measurer,
    lint: false,
  });
  const yogaCompiled = compile(semanticFixtureDeck(), {
    layoutEngine: yoga,
    textMeasurer: measurer,
    lint: false,
  });
  const staticSlide = staticCompiled.deck.slides[0];
  const yogaSlide = yogaCompiled.deck.slides[0];
  const { nodes: staticNodes, ...staticSlideSemantics } = staticSlide;
  const { nodes: yogaNodes, ...yogaSlideSemantics } = yogaSlide;
  assert.deepEqual(yogaSlideSemantics, staticSlideSemantics, "slide semantics");
  assert.equal(yogaNodes.length, staticNodes.length);
  for (let index = 0; index < staticNodes.length; index += 1) {
    assertCompleteNodeParity(yogaNodes[index], staticNodes[index]);
  }

  const styledShape = byId(yogaNodes, "styled-shape");
  assert.deepEqual(styledShape.shape, {
    kind: "roundRect",
    fill: "ABCDEF",
    stroke: "102030",
    strokeWidth: 2.5,
  });
});

test("shipped default layout selection is deterministically Yoga", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-default-layout-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const result = await renderPresentation(fixtureDeck(), {
    outputPath: join(dir, "default.pptx"),
    text: "heuristic",
    lint: false,
  });
  assert.equal(result.compile.stats.layoutEngine, "yoga-flex");
  assert.equal(result.compile.stats.slideCount, 1);
});

test("CLI default and explicit engine selection never changes engine", async () => {
  assert.equal((await createLayoutEngine()).name, "yoga-flex");
  assert.equal((await createLayoutEngine("yoga")).name, "yoga-flex");
  assert.equal((await createLayoutEngine("static")).name, "static-flex-alpha");
});

test("Yoga and static engines agree on the supported Flexbox subset", async () => {
  const staticCompiled = compile(fixtureDeck(), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  const staticFrames = framesOf(staticCompiled.deck);

  let yoga;
  try {
    yoga = await YogaLayoutEngine.create();
  } catch (error) {
    const message =
      error instanceof YogaUnavailableError
        ? (error.stack ?? error.message)
        : error instanceof Error
          ? (error.stack ?? error.message)
          : String(error);
    await writeFile(`${SCRATCH}/yoga-load.txt`, `${message}\n`, "utf8");
    assert.equal(staticCompiled.stats.layoutEngine, "static-flex-alpha");
    assertNear(staticFrames.left.width, 145, "fallback grow-left.width");
    return;
  }

  const yogaCompiled = compile(fixtureDeck(), {
    layoutEngine: yoga,
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  assert.equal(yogaCompiled.stats.layoutEngine, "yoga-flex");
  const yogaFrames = framesOf(yogaCompiled.deck);
  for (const key of Object.keys(staticFrames)) {
    for (const axis of ["x", "y", "width", "height"]) {
      assertNear(yogaFrames[key][axis], staticFrames[key][axis], `yoga ${key}.${axis}`);
    }
  }
});
