import {
  applyDeckPatch,
  computeDeckRevision,
  DECK_PATCH_SCHEMA_VERSION,
  normalizeDeck,
  profileViewers,
  slideAccessibility,
  slideReadingOrder,
  slideTitleNode,
  toDeckSpec,
  type CompileResult,
  type DeckPatch,
  type Diagnostic,
  type LayoutNode,
  type RawChild,
  type RawElement,
  type SetPropsOperation,
  type SlideAccessibility,
} from "@pptx-ui/core";

export type DeckReviewMode = "review" | "audit" | "explain" | "suggest" | "fix";
export interface DeckReviewOptions {
  slide?: string;
  node?: string;
  /** Matching authored tree for ID checks and in-memory patch validation. */
  source?: RawElement;
}
export interface DeckReviewFinding {
  category:
    | "hierarchy"
    | "density"
    | "typography"
    | "consistency"
    | "accessibility"
    | "compatibility"
    | "editability"
    | "layout";
  code: string;
  severity: Diagnostic["severity"];
  message: string;
  suggestion: string;
  slideId?: string;
  nodeId?: string;
}

function explainNode(node: LayoutNode) {
  const text = node.text;
  return {
    id: node.id,
    type: node.type,
    role: node.role,
    frame: { ...node.frame },
    ...(text && {
      typography: {
        font: text.fontFamilyUsed ?? text.fontFamily,
        size: text.fontSize,
        weight: text.fontWeight,
        lines: text.lines.length,
        overflowed: text.overflowed,
        truncated: text.truncated,
      },
    }),
    ...(node.image && {
      image: { decorative: !!node.image.decorative, hasAlt: !!node.image.alt.trim(), exportAs: node.image.exportAs },
    }),
    ...(node.chart && {
      chart: { kind: node.chart.kind, series: node.chart.series.length, categories: node.chart.categories.length },
    }),
    ...(node.table && {
      table: { rows: node.table.rows.length, columns: node.table.columns.length, header: node.table.header },
    }),
  };
}

export interface DeckReviewSlide extends Omit<SlideAccessibility, "title" | "slideId"> {
  id: string;
  wordCount: number;
  nodeCount: number;
  editable: { text: number; tables: number; charts: number };
  fonts: string[];
  sizes: number[];
  nodes?: ReturnType<typeof explainNode>[];
}

export interface DeckReview {
  format: "pptx-ui/deck-review/v1";
  mode: DeckReviewMode;
  deckId: string;
  revision: string;
  profile: CompileResult["deck"]["compatibility"];
  viewerTargets: readonly string[];
  viewerVerification: "unverified";
  summary: { slideCount: number; nodeCount: number; wordCount: number; errors: number; warnings: number; info: number };
  slides: DeckReviewSlide[];
  findings: DeckReviewFinding[];
  suggestions?: { action: string; code: string; slideId?: string; nodeId?: string }[];
  patches: DeckPatch[];
  fixNote?: string;
}

function flatten(nodes: readonly LayoutNode[]): LayoutNode[] {
  return nodes.flatMap((node) => [node, ...flatten(node.children)]);
}

function authoredElements(source: RawElement) {
  const elements = new Map<string, RawElement>();
  function visit(child: RawChild) {
    if (!child || typeof child !== "object") return;
    if (!("props" in child)) return child.forEach(visit);
    if (typeof child.props.id === "string") elements.set(child.props.id, child);
    child.children.forEach(visit);
  }
  visit(source);
  return elements;
}

// Count visible copy, including table cells, without treating numeric chart data as prose.
function words(node: LayoutNode) {
  const copy = [node.text?.text, node.chart?.title];
  if (node.table) {
    if (node.table.header) copy.push(...node.table.columns.map((column) => column.header));
    for (const row of node.table.rows) copy.push(...row.map((cell) => cell.text));
  }
  return copy.join(" ").match(/\S+/gu)?.length ?? 0;
}

function category(code: string): DeckReviewFinding["category"] {
  if (code.startsWith("a11y/")) return "accessibility";
  if ((code.startsWith("font/") && !code.includes("viewer")) || code === "text/small-font") return "typography";
  if (/^(asset|chart|font|compatibility)\//.test(code)) return "compatibility";
  return "layout";
}

// Limit chart proposals to short, verbatim data series. Leave inferred takeaways to the author.
function chartDescription(chart: NonNullable<LayoutNode["chart"]>) {
  const series = chart.series[0];
  if (
    chart.alt?.trim() ||
    chart.title?.trim() ||
    chart.kind === "scatter" ||
    !series ||
    !series.name.trim() ||
    chart.series.length !== 1 ||
    chart.categories.length < 1 ||
    chart.categories.length > 6 ||
    series.values.length !== chart.categories.length ||
    !series.values.every(Number.isFinite) ||
    chart.categories.some((label) => !label.trim())
  )
    return;
  const pairs = chart.categories.map((label, index) => label + " " + series.values[index]);
  const description = series.name + " — " + pairs.join(", ") + ".";
  return description.length <= 240 ? description : undefined;
}

function validatedPatch(source: RawElement, baseRevision: string, operations: SetPropsOperation[]): DeckPatch {
  const patch: DeckPatch = {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    baseRevision,
    operations,
    id: "review-" + baseRevision,
    actor: "pptx-ui/review",
    reason: "Add accessible descriptions from existing headings and chart data.",
  };
  const applied = applyDeckPatch(source, patch);
  normalizeDeck(applied.root);
  if (applyDeckPatch(applied.root, applied.inverse).revision !== baseRevision) {
    throw new Error("Review patch failed its undo check.");
  }
  return { ...patch, id: patch.id + "-" + applied.revision };
}

/** Read-only analysis of a compiled semantic deck. No viewer is launched and no source is written. */
export function reviewDeck(compiled: CompileResult, mode: DeckReviewMode, options: DeckReviewOptions = {}): DeckReview {
  const { deck } = compiled;
  const { source } = options;
  if (source && computeDeckRevision(source) !== deck.sourceRevision)
    throw new Error("Review source revision does not match the compiled deck.");
  const revision = source ? toDeckSpec(source).provenance.revision : deck.sourceRevision;
  const authored = source && authoredElements(source);
  const findings: DeckReviewFinding[] = [];
  const slides: DeckReviewSlide[] = [];
  const operations: SetPropsOperation[] = [];
  const selected = new Set<string>();
  const titleSizes = deck.slides
    .filter((s) => !s.hidden)
    .map(slideTitleNode)
    .filter((n) => n?.role === "title" && n.text)
    .map((n) => n!.text!.fontSize);
  const counts = new Map<number, number>();
  for (const size of titleSizes) counts.set(size, (counts.get(size) ?? 0) + 1);
  const typical = [...counts].find(([, count]) => count >= 3 && count > titleSizes.length / 2)?.[0];

  for (const slide of deck.slides) {
    if (options.slide !== undefined && options.slide !== slide.id) continue;
    const all = flatten(slide.nodes);
    const target = all.find((node) => node.id === options.node);
    if (options.node !== undefined && !target) continue;
    const nodes = target ? flatten([target]) : all;
    const ids = new Set(nodes.map((n) => n.id));
    ids.forEach((id) => selected.add(id));
    const content = slideReadingOrder(slide).filter((node) => ids.has(node.id));
    const { titleNodeId, titleSource } = slideAccessibility(slide);
    const text = content.flatMap((node) => (node.text ? [node.text] : []));
    const fonts = [...new Set(text.map((t) => t.fontFamilyUsed ?? t.fontFamily))].sort();
    const sizes = [...new Set(text.map((t) => t.fontSize))].sort((a, b) => b - a);
    const wordCount = content.reduce((total, node) => total + words(node), 0);
    slides.push({
      id: slide.id,
      titleSource,
      ...(titleNodeId && { titleNodeId }),
      readingOrder: content.map((n) => n.id),
      nodeCount: nodes.length,
      wordCount,
      fonts,
      sizes,
      editable: {
        text: text.length,
        tables: content.filter((n) => n.table).length,
        charts: content.filter((n) => n.chart).length,
      },
      ...(mode === "explain" && { nodes: nodes.map(explainNode) }),
    });
    function advise(
      category: DeckReviewFinding["category"],
      code: string,
      message: string,
      suggestion: string,
      nodeId = target?.id,
    ) {
      findings.push({
        category,
        code,
        message,
        suggestion,
        severity: "info",
        slideId: slide.id,
        ...(nodeId && { nodeId }),
      });
    }
    if (authored) {
      const anonymous = content.filter((n) => !authored.has(n.id));
      if (anonymous.length)
        advise(
          "editability",
          "editability/implicit-id",
          anonymous.length + " content objects lack an explicit source ID.",
          "Give each editable object a stable id before targeting it with a patch.",
          anonymous[0]?.id,
        );
      if (!target && !authored.has(slide.id))
        advise(
          "editability",
          "editability/implicit-slide-id",
          "This slide has no explicit source ID.",
          "Assign the slide a stable id.",
        );
    }
    for (const node of content) {
      if (node.image?.exportAs === "safe-raster")
        advise(
          "editability",
          "editability/raster",
          "This image requests raster export.",
          "Keep any text or data that must remain editable in native objects.",
          node.id,
        );
      if (mode === "fix" && node.chart && authored?.get(node.id)?.type === "chart") {
        const alt = chartDescription(node.chart);
        if (alt) operations.push({ type: "set-props", targetId: node.id, props: { alt } });
      }
    }
    if (mode === "fix" && !target && titleSource === "missing" && authored?.get(slide.id)?.type === "slide") {
      const headings = content.filter((n) => n.role === "heading" && n.text);
      const heading = headings[0]?.text?.text.trim();
      if (headings.length === 1 && heading && heading.length <= 90 && !heading.includes("\n")) {
        operations.push({ type: "set-props", targetId: slide.id, props: { title: heading } });
      }
    }
    if (mode === "audit") continue;
    if (wordCount > 80)
      advise(
        "density",
        "design/dense-copy",
        wordCount + " visible words exceed the 80-word review guideline.",
        "Keep the main conclusion and move supporting detail to notes or a second slide.",
      );
    if (fonts.length > 3)
      advise(
        "typography",
        "design/font-families",
        fonts.length + " text families are in use.",
        "Check fallback fonts and use the theme heading and body families for related text.",
      );
    if (sizes.length > 5)
      advise(
        "typography",
        "design/type-scale",
        sizes.length + " text sizes are in use.",
        "Group similar labels and paragraphs under shared type roles.",
      );
    const title = content.find((n) => n.id === titleNodeId);
    if (title?.text) {
      const size = title.text.fontSize;
      const body = content.filter((n) => n.role === "body" && n.text).map((n) => n.text!.fontSize);
      if (body.length && size <= Math.max(...body))
        advise(
          "hierarchy",
          "design/title-scale",
          "The title is " + size + " pt and body copy reaches " + Math.max(...body) + " pt.",
          "Increase title emphasis through weight, space or size while keeping body copy legible.",
          title.id,
        );
      if (!slide.hidden && title.role === "title" && typical && Math.abs(size - typical) >= 4)
        advise(
          "consistency",
          "design/title-consistency",
          "This " + size + " pt title differs from the usual " + typical + " pt title.",
          "Use the shared title style unless this slide deliberately breaks the pattern.",
          title.id,
        );
    }
  }
  if (options.slide !== undefined && !deck.slides.some((slide) => slide.id === options.slide))
    throw new Error("Unknown slide ID: " + options.slide);
  if (options.node !== undefined && !selected.has(options.node))
    throw new Error("Unknown node ID in review scope: " + options.node);
  const slideIds = new Set(slides.map((slide) => slide.id));
  for (const d of compiled.diagnostics) {
    if (d.slideId && !slideIds.has(d.slideId)) continue;
    if (options.node !== undefined && (!d.nodeId || !selected.has(d.nodeId))) continue;
    if (options.slide !== undefined && !d.slideId && !(d.nodeId && selected.has(d.nodeId))) continue;
    findings.push({
      category: category(d.code),
      code: d.code,
      message: d.message,
      severity: d.severity,
      suggestion: d.suggestion ?? "Inspect the affected object and recompile after editing.",
      ...(d.slideId && { slideId: d.slideId }),
      ...(d.nodeId && { nodeId: d.nodeId }),
    });
  }
  const rank = { error: 0, warning: 1, info: 2 };
  findings.sort((a, b) => rank[a.severity] - rank[b.severity]);
  const patches = source && operations.length ? [validatedPatch(source, revision, operations)] : [];
  return {
    format: "pptx-ui/deck-review/v1",
    mode,
    deckId: deck.id,
    revision,
    profile: deck.compatibility,
    viewerTargets: profileViewers(deck.compatibility),
    viewerVerification: "unverified",
    summary: {
      slideCount: slides.length,
      nodeCount: slides.reduce((sum, slide) => sum + slide.nodeCount, 0),
      wordCount: slides.reduce((sum, slide) => sum + slide.wordCount, 0),
      errors: findings.filter((f) => f.severity === "error").length,
      warnings: findings.filter((f) => f.severity === "warning").length,
      info: findings.filter((f) => f.severity === "info").length,
    },
    slides,
    findings,
    patches,
    ...(mode === "suggest" && {
      suggestions: findings.map(({ suggestion, code, slideId, nodeId }) => ({
        action: suggestion,
        code,
        ...(slideId && { slideId }),
        ...(nodeId && { nodeId }),
      })),
    }),
    ...(mode === "fix" && {
      fixNote: !source
        ? "Supply the matching source to validate patch proposals."
        : patches.length
          ? "Review the proposed accessibility metadata before applying it. No changes were written."
          : "No reversible metadata changes were identified for explicit IDs in this scope.",
    }),
  };
}
