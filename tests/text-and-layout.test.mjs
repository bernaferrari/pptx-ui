import test from "node:test";
import assert from "node:assert/strict";
import { compile } from "@pptx-ui/core";
import { Box, Deck, Row, Slide } from "@pptx-ui/jsx";
import { StaticLayoutEngine } from "@pptx-ui/layout";
import { HeuristicTextMeasurer } from "@pptx-ui/text";

const baseStyle = {
  fontFamily: "Arial",
  fontSize: 20,
  minFontSize: 8,
  fontWeight: 400,
  italic: false,
  lineHeight: 1.2,
  letterSpacing: 0,
  horizontalSafety: 1,
  verticalSafety: 1,
};

test("text measurement reports, shrinks and truncates according to explicit policy", () => {
  const measurer = new HeuristicTextMeasurer();
  const overflowing = measurer.measure({
    text: "A deliberately long presentation title that cannot fit",
    width: 80,
    height: 24,
    maxLines: 1,
    style: { ...baseStyle, overflow: "error" },
  });
  assert.equal(overflowing.overflowed, true);

  const shrunk = measurer.measure({
    text: "Measured title",
    width: 115,
    height: 24,
    maxLines: 1,
    style: { ...baseStyle, overflow: "shrink" },
  });
  assert.equal(shrunk.overflowed, false);
  assert.ok(shrunk.fontSize <= 20 && shrunk.fontSize >= 8);

  const truncated = measurer.measure({
    text: "A deliberately long sentence for a single line",
    width: 90,
    height: 24,
    maxLines: 1,
    style: { ...baseStyle, overflow: "truncate" },
  });
  assert.equal(truncated.truncated, true);
  assert.equal(truncated.overflowed, false);
  assert.match(truncated.lines[0], /…$/u);
});

test("truncate limits emitted lines to the full lines that fit the text-box height", () => {
  const measurer = new HeuristicTextMeasurer();
  const result = measurer.measure({
    text: "First\nSecond\nThird",
    width: 200,
    height: 48,
    style: { ...baseStyle, overflow: "truncate" },
  });

  assert.deepEqual(result.lines, ["First", "Second…"]);
  assert.equal(result.height, 48);
  assert.equal(result.truncated, true);
  assert.equal(result.overflowed, false);
});

test("clip limits emitted lines to the full lines that fit the text-box height", () => {
  const measurer = new HeuristicTextMeasurer();
  const result = measurer.measure({
    text: "First\nSecond\nThird",
    width: 200,
    height: 48,
    style: { ...baseStyle, overflow: "clip" },
  });

  assert.deepEqual(result.lines, ["First", "Second"]);
  assert.equal(result.height, 48);
  assert.equal(result.truncated, false);
  assert.equal(result.overflowed, false);
});

test("height and maxLines use the tighter line limit for truncate and clip", () => {
  const measurer = new HeuristicTextMeasurer();
  for (const overflow of ["truncate", "clip"]) {
    const maxLinesIsTighter = measurer.measure({
      text: "First\nSecond\nThird",
      width: 200,
      height: 48,
      maxLines: 1,
      style: { ...baseStyle, overflow },
    });
    assert.deepEqual(
      maxLinesIsTighter.lines,
      overflow === "truncate" ? ["First…"] : ["First"],
    );
    assert.equal(maxLinesIsTighter.height, 24);
    assert.equal(maxLinesIsTighter.overflowed, false);

    const heightIsTighter = measurer.measure({
      text: "First\nSecond\nThird",
      width: 200,
      height: 48,
      maxLines: 3,
      style: { ...baseStyle, overflow },
    });
    assert.deepEqual(
      heightIsTighter.lines,
      overflow === "truncate" ? ["First", "Second…"] : ["First", "Second"],
    );
    assert.equal(heightIsTighter.height, 48);
    assert.equal(heightIsTighter.overflowed, false);
  }
});

test("static layout distributes flex growth and gap in point units", () => {
  const source = Deck({
    id: "layout-deck",
    layout: { width: 400, height: 200 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "layout-slide",
      style: { padding: 0 },
      children: Row({
        id: "row",
        style: { width: 300, height: 100, gap: 10 },
        children: [
          Box({ id: "left", style: { flexGrow: 1, flexBasis: 0 } }),
          Box({ id: "right", style: { flexGrow: 1, flexBasis: 0 } }),
        ],
      }),
    }),
  });
  const result = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  const row = result.deck.slides[0].nodes[0];
  assert.equal(row.id, "row");
  assert.equal(row.children.length, 2);
  assert.ok(Math.abs(row.children[0].frame.width - 145) < 0.01);
  assert.ok(Math.abs(row.children[1].frame.width - 145) < 0.01);
  assert.ok(Math.abs(row.children[1].frame.x - 155) < 0.01);
});
