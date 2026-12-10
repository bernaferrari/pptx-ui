import test from "node:test";
import assert from "node:assert/strict";
import { compile, defineTheme, normalizeDeck, token } from "@pptx-ui/core";
import { Box, Deck, Grid, Shape, Slide, Text, ThemeProvider } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";

function findNode(nodes, id) {
  for (const node of nodes) {
    if (node.id === id) return node;
    const nested = findNode(node.children, id);
    if (nested) return nested;
  }
  return undefined;
}

test("normalization skips explicit IDs when allocating generated IDs", () => {
  const normalized = normalizeDeck(
    Deck({
      id: "collision-deck",
      children: Slide({
        id: "collision-slide",
        children: [
          Text({ id: "text-1", children: "Explicit" }),
          Text({ children: "First implicit" }),
          Text({ children: "Second implicit" }),
          Shape({ id: "shape-2", shape: "rect" }),
          Shape({ shape: "rect" }),
          Shape({ shape: "rect" }),
        ],
      }),
    }),
  );

  assert.deepEqual(
    normalized.slides[0].nodes.filter((node) => node.type === "text").map((node) => node.id),
    ["text-1", "text-2", "text-3"],
  );
  assert.deepEqual(
    normalized.slides[0].nodes.filter((node) => node.type === "shape").map((node) => node.id),
    ["shape-2", "shape-1", "shape-3"],
  );
  assert.equal(new Set(normalized.slides[0].nodes.map((node) => node.id)).size, 6);
});

test("normalization still rejects duplicate explicit IDs", () => {
  assert.throws(
    () =>
      normalizeDeck(
        Deck({
          children: Slide({
            children: [Text({ id: "duplicate", children: "One" }), Text({ id: "duplicate", children: "Two" })],
          }),
        }),
      ),
    (error) => error?.name === "AuthoringError" && /Duplicate element id: duplicate/u.test(error.message),
  );
});

test("semantic themes cascade from deck to slide to scoped provider", () => {
  const theme = defineTheme({
    name: "Cascade test",
    colors: { primary: "AA0000" },
    slide: { padding: 0 },
  });
  const source = Deck({
    id: "theme-deck",
    layout: { width: 320, height: 180 },
    theme,
    children: Slide({
      id: "theme-slide",
      title: "Theme cascade",
      theme: { colors: { primary: "00AA00" } },
      style: { padding: 0 },
      children: ThemeProvider({
        value: { colors: { primary: "0000FF" } },
        children: Text({
          id: "scoped-text",
          role: "body",
          style: {
            width: 180,
            height: 40,
            color: token("colors.primary"),
          },
          children: "Scoped color",
        }),
      }),
    }),
  });

  const result = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  const text = findNode(result.deck.slides[0].nodes, "scoped-text");
  assert.ok(text?.text);
  assert.equal(text.text.color, "0000FF");
  assert.equal(result.deck.theme.colors.primary, "AA0000");
  assert.equal(result.diagnostics.length, 0);
});

test("Grid expands into deterministic equal columns without adding CSS Grid to the layout contract", () => {
  const source = Deck({
    id: "grid-deck",
    layout: { width: 300, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "grid-slide",
      style: { padding: 0 },
      children: Grid({
        id: "grid",
        columns: 2,
        rows: 2,
        columnGap: 10,
        rowGap: 10,
        style: { width: 210, height: 110 },
        children: [
          Box({ id: "cell-a", style: { flexGrow: 1 } }),
          Box({ id: "cell-b", style: { flexGrow: 1 } }),
          Box({ id: "cell-c", style: { flexGrow: 1 } }),
          Box({ id: "cell-d", style: { flexGrow: 1 } }),
        ],
      }),
    }),
  });

  const result = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  const grid = findNode(result.deck.slides[0].nodes, "grid");
  assert.ok(grid);
  assert.equal(grid.children.length, 2);
  const [firstRow, secondRow] = grid.children;
  assert.equal(firstRow.children.length, 2);
  assert.equal(secondRow.children.length, 2);
  assert.ok(Math.abs(firstRow.children[0].frame.width - 100) < 0.01);
  assert.ok(Math.abs(firstRow.children[1].frame.x - 110) < 0.01);
  assert.ok(Math.abs(secondRow.frame.y - 60) < 0.01);
});

test("brand themes derive accessible neutral copy and presentation-specific ink tokens", async () => {
  const { colorContrastRatio } = await import("@pptx-ui/core");
  const { createBrandTheme, themeContrastSummary } = await import("pptx-ui/components");
  const { midnightTheme } = await import("../examples/themes/midnight.ts");
  const theme = createBrandTheme({
    name: "Bright brand",
    primary: "8DE8D6",
    accent: "F4B942",
    background: "F7F8FA",
    foreground: "142231",
  });

  assert.ok(colorContrastRatio(theme.colors.mutedForeground, theme.colors.background) >= 4.49);
  assert.ok(colorContrastRatio(theme.colors.primaryInk, theme.colors.background) >= 4.49);
  assert.ok(colorContrastRatio(theme.colors.primaryForeground, theme.colors.primary) >= 4.49);
  assert.ok(themeContrastSummary(theme).foregroundOnBackground >= 6.99);
  assert.ok(colorContrastRatio(midnightTheme.colors.card, midnightTheme.colors.background) < 1.5);
  assert.ok(colorContrastRatio(midnightTheme.colors.mutedForeground, midnightTheme.colors.card) >= 4.49);

  const minimalDark = createBrandTheme({ primary: "57D6BE", mode: "dark" });
  assert.equal(minimalDark.colors.background, "081423");
  assert.ok(colorContrastRatio(minimalDark.colors.foreground, minimalDark.colors.background) >= 6.99);
  assert.ok(colorContrastRatio(minimalDark.colors.primaryInk, minimalDark.colors.card) >= 4.49);
});
