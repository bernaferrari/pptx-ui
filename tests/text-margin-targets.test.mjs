import test from "node:test";
import assert from "node:assert/strict";
import { compile, defaultTheme, resolveThemeForProfile } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";

const theme = {
  textMetrics: {
    horizontalSafety: 1.035,
    targets: { "google-slides-safe": { horizontalSafety: 1.2 }, native: { verticalSafety: 1.1 } },
  },
};

function headline(compatibility, slideTheme) {
  const source = Deck({
    id: "margins",
    theme,
    compatibility,
    children: Slide({
      id: "s",
      ...(slideTheme === undefined ? {} : { theme: slideTheme }),
      children: Text({
        id: "t",
        role: "body",
        style: { width: 240 },
        children: "Renewals grew in both regions this quarter.",
      }),
    }),
  });
  const result = compile(source, { layoutEngine: new StaticLayoutEngine(), textMeasurer: new HeuristicTextMeasurer() });
  const node = result.deck.slides[0].nodes.find((candidate) => candidate.id === "t");
  return { deck: result.deck, slide: result.deck.slides[0], node };
}

test("a profile's text safety target replaces the theme's factors for that deck", () => {
  const portable = headline("portable");
  const slides = headline("google-slides-safe");
  assert.equal(portable.deck.theme.textMetrics.horizontalSafety, 1.035);
  assert.equal(slides.deck.theme.textMetrics.horizontalSafety, 1.2);
  assert.equal(slides.deck.theme.textMetrics.verticalSafety, defaultTheme.textMetrics.verticalSafety);
  assert.equal(headline("native").deck.theme.textMetrics.verticalSafety, 1.1);
  // The layout records effective factors, not the target table.
  assert.equal("targets" in slides.deck.theme.textMetrics, false);
  // A wider safety margin measures wider text, so lines break earlier in the same box.
  assert.deepEqual(portable.node.text.lines, ["Renewals grew in both regions", "this quarter."]);
  assert.deepEqual(slides.node.text.lines, ["Renewals grew in both", "regions this quarter."]);
});

test("a slide theme's explicit factor wins over the deck's target", () => {
  const target = headline("google-slides-safe");
  const explicit = headline("google-slides-safe", { textMetrics: { horizontalSafety: 1.035 } });
  const portable = headline("portable");
  assert.deepEqual(explicit.node.text.lines, portable.node.text.lines);
  assert.notDeepEqual(explicit.node.text.lines, target.node.text.lines);
  const targeted = resolveThemeForProfile(
    { ...defaultTheme, textMetrics: { ...defaultTheme.textMetrics, targets: { portable: { horizontalSafety: 1.3 } } } },
    "portable",
  );
  assert.equal(targeted.textMetrics.horizontalSafety, 1.3);
  assert.equal(resolveThemeForProfile(defaultTheme, "portable"), defaultTheme);
});

test("invalid target factors fail instead of shrinking text", () => {
  assert.throws(
    () =>
      resolveThemeForProfile(
        { ...defaultTheme, textMetrics: { ...defaultTheme.textMetrics, targets: { native: { horizontalSafety: 0 } } } },
        "native",
      ),
    /textMetrics\.targets\.native\.horizontalSafety must be a finite positive number/u,
  );
});
