import type { Frame, LayoutDeck, LayoutNode, LayoutSlide } from "./types.js";

/** Text roles that name a slide. The first visible one is the slide's accessible title. */
export const TITLE_ROLES: ReadonlySet<string> = new Set(["title", "display"]);

function visible(node: LayoutNode): boolean {
  return (node.style.opacity ?? 1) > 0;
}

function walk(nodes: readonly LayoutNode[], visitor: (node: LayoutNode) => boolean | void): void {
  for (const node of nodes) {
    if (!visible(node)) continue;
    if (visitor(node) === false) continue;
    walk(node.children, visitor);
  }
}

/** The text node that screen readers should announce as the slide title, if any. */
export function slideTitleNode(slide: LayoutSlide): LayoutNode | undefined {
  let found: LayoutNode | undefined;
  walk(slide.nodes, (node) => {
    if (found) return false;
    if (node.type === "text" && node.role !== undefined && TITLE_ROLES.has(node.role) && node.text?.text.trim()) {
      found = node;
      return false;
    }
  });
  return found;
}

export type SlideTitleSource = "text" | "hidden" | "missing";

export interface SlideAccessibility {
  readonly slideId: string;
  /** `text`: a visible title-role text node; `hidden`: an off-slide title from `<Slide title>`; `missing`: neither. */
  readonly titleSource: SlideTitleSource;
  readonly titleNodeId?: string;
  readonly title?: string;
  /** Meaningful objects in the order assistive technology reads them, which is PPTX paint order. */
  readonly readingOrder: readonly string[];
}

function isContent(node: LayoutNode): boolean {
  if (node.type === "text") return Boolean(node.text?.text.trim());
  if (node.type === "image") return node.image?.decorative !== true;
  return node.type === "table" || node.type === "chart";
}

/** Meaningful node ids in emission (and reading) order. */
export function slideReadingOrder(slide: LayoutSlide): LayoutNode[] {
  return orderedContent(slide).map((entry) => entry.node);
}

function orderedContent(slide: LayoutSlide): Array<{ node: LayoutNode; region?: LayoutNode }> {
  const order: Array<{ node: LayoutNode; region?: LayoutNode }> = [];
  const visit = (nodes: readonly LayoutNode[], region: LayoutNode | undefined) => {
    for (const node of nodes) {
      if (!visible(node)) continue;
      if (isContent(node)) order.push(region ? { node, region } : { node });
      visit(node.children, region ?? (node.style.readingOrder === "source" ? node : undefined));
    }
  };
  visit(slide.nodes, undefined);
  return order;
}

export function slideAccessibility(slide: LayoutSlide): SlideAccessibility {
  const titleNode = slideTitleNode(slide);
  const title = titleNode?.text?.text ?? slide.title;
  return {
    slideId: slide.id,
    titleSource: titleNode ? "text" : slide.title?.trim() ? "hidden" : "missing",
    ...(titleNode ? { titleNodeId: titleNode.id } : {}),
    ...(title?.trim() ? { title } : {}),
    readingOrder: slideReadingOrder(slide).map((node) => node.id),
  };
}

export function deckAccessibility(deck: LayoutDeck): SlideAccessibility[] {
  return deck.slides.map(slideAccessibility);
}

function overlapsHorizontally(a: Frame, b: Frame): boolean {
  return a.x < b.x + b.width && b.x < a.x + a.width;
}

/**
 * Pairs where an object read earlier sits entirely below a later one in the
 * same column. Screen readers follow paint order, so the slide reads out of order.
 */
export function readingOrderConflicts(
  slide: LayoutSlide,
): Array<{ readonly first: LayoutNode; readonly later: LayoutNode }> {
  const order = orderedContent(slide);
  const conflicts: Array<{ first: LayoutNode; later: LayoutNode }> = [];
  for (let index = 0; index < order.length; index += 1) {
    const { node: first, region } = order[index]!;
    for (const { node: later, region: laterRegion } of order.slice(index + 1)) {
      // Inside one source-ordered region, source order is the declared reading order.
      if (region !== undefined && region === laterRegion) continue;
      if (later.frame.y + later.frame.height <= first.frame.y && overlapsHorizontally(first.frame, later.frame)) {
        conflicts.push({ first, later });
        break;
      }
    }
  }
  return conflicts;
}

/** A sentence describing a chart's data, used when the author gives no `alt`. */
export function chartSummary(chart: NonNullable<LayoutNode["chart"]>): string {
  const kind = `${chart.stacked ? "stacked " : ""}${chart.kind} chart`;
  const series = chart.series.map((entry) => entry.name).filter(Boolean);
  const categories = chart.categories;
  const span =
    chart.kind === "scatter" || categories.length === 0
      ? ""
      : categories.length === 1
        ? ` for ${categories[0]}`
        : ` from ${categories[0]} to ${categories.at(-1)}`;
  const named = chart.title ? `${chart.title}: ${kind}` : kind.charAt(0).toUpperCase() + kind.slice(1);
  return `${named}${series.length ? ` of ${series.join(", ")}` : ""}${span}.`;
}
