import { isDeckSpec, toRawElement, type CompileInput } from "./deckspec.js";
import { formatDiagnostic } from "./diagnostics.js";
import { lintDeck } from "./lint.js";
import { withFontRegistry } from "./fonts.js";
import { normalizeDeck } from "./normalize.js";
import type { CompileOptions, CompileResult, DeckProps, LayoutNode } from "./types.js";

function countNodes(nodes: readonly LayoutNode[]): { nodes: number; text: number; overflow: number } {
  let total = 0;
  let text = 0;
  let overflow = 0;
  for (const node of nodes) {
    total += 1;
    if (node.text) {
      text += 1;
      if (node.text.overflowed) overflow += 1;
    }
    const childCount = countNodes(node.children);
    total += childCount.nodes;
    text += childCount.text;
    overflow += childCount.overflow;
  }
  return { nodes: total, text, overflow };
}

export function compile(input: CompileInput, options: CompileOptions): CompileResult {
  const started = performance.now();
  const element = isDeckSpec(input) ? toRawElement(input) : input;
  const normalized = normalizeDeck(element);
  const textMeasurer = withFontRegistry(options.textMeasurer, (element.props as DeckProps).fonts);
  const deck = options.layoutEngine.layout(normalized, textMeasurer);
  const diagnostics = options.lint === false ? [] : lintDeck(deck);
  const errors = diagnostics.filter((diagnostic) => diagnostic.severity === "error");
  if (options.strict && errors.length > 0) {
    const summary = errors.map((error) => formatDiagnostic(error)).join("\n");
    throw new Error(`PPTX UI compilation failed with ${errors.length} error(s):\n${summary}`);
  }

  const totals = deck.slides.reduce(
    (accumulator, slide) => {
      const count = countNodes(slide.nodes);
      accumulator.nodes += count.nodes;
      accumulator.text += count.text;
      accumulator.overflow += count.overflow;
      return accumulator;
    },
    { nodes: 0, text: 0, overflow: 0 },
  );

  return {
    deck,
    diagnostics,
    stats: {
      slideCount: deck.slides.length,
      nodeCount: totals.nodes,
      textNodeCount: totals.text,
      overflowCount: totals.overflow,
      durationMs: performance.now() - started,
      layoutEngine: options.layoutEngine.name,
      textMeasurer: options.textMeasurer.name,
    },
  };
}
