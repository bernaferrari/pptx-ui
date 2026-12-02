import {
  resolveDimension,
  resolveEdges,
  type AlignItems,
  type BaseStyle,
  type Dimension,
  type Frame,
  type LayoutDeck,
  type LayoutEngine,
  type LayoutNode,
  type NormalizedDeck,
  type NormalizedNode,
  type NormalizedSlide,
  type TextMeasurer,
} from "@pptx-ui/core";
import { resolveSlideConnectors } from "./connectors.js";
import { decorateLayoutNode } from "./decorate.js";
import { contentBox, resolveTextVisuals, transformText } from "./style.js";

interface IntrinsicSize {
  width: number;
  height: number;
}

interface FlexItem {
  node: NormalizedNode;
  margin: ReturnType<typeof resolveEdges>;
  baseMain: number;
  intrinsicCross: number;
  grow: number;
  shrink: number;
  main: number;
  cross: number;
  minMain?: number;
  maxMain?: number;
}

function clamp(value: number, minimum?: number, maximum?: number): number {
  let result = value;
  if (minimum !== undefined) result = Math.max(result, minimum);
  if (maximum !== undefined) result = Math.min(result, maximum);
  return result;
}

function explicitDimension(value: Dimension | undefined, parent: number): number | undefined {
  return resolveDimension(value, parent);
}

function axis(style: BaseStyle, direction: "row" | "column") {
  return direction === "row"
    ? {
        main: style.width,
        cross: style.height,
        minMain: style.minWidth,
        maxMain: style.maxWidth,
        minCross: style.minHeight,
        maxCross: style.maxHeight,
      }
    : {
        main: style.height,
        cross: style.width,
        minMain: style.minHeight,
        maxMain: style.maxHeight,
        minCross: style.minWidth,
        maxCross: style.maxWidth,
      };
}

function gapFor(style: BaseStyle, direction: "row" | "column"): number {
  if (direction === "row") return style.columnGap ?? style.gap ?? 0;
  return style.rowGap ?? style.gap ?? 0;
}

function alignFor(node: NormalizedNode, parentStyle: BaseStyle): AlignItems {
  const own = node.style.alignSelf;
  if (own && own !== "auto") return own;
  return parentStyle.alignItems ?? "stretch";
}

function intrinsicSize(
  node: NormalizedNode,
  availableWidth: number,
  availableHeight: number,
  textMeasurer: TextMeasurer,
): IntrinsicSize {
  const style = node.style;
  const width = explicitDimension(style.width, availableWidth);
  const height = explicitDimension(style.height, availableHeight);
  const minWidth = explicitDimension(style.minWidth, availableWidth);
  const maxWidth = explicitDimension(style.maxWidth, availableWidth);
  const minHeight = explicitDimension(style.minHeight, availableHeight);
  const maxHeight = explicitDimension(style.maxHeight, availableHeight);

  if (node.type === "text") {
    const visuals = resolveTextVisuals(node);
    const text = transformText(node.text ?? "", visuals.textTransform);
    const measured = textMeasurer.measure({
      textWrap: visuals.textWrap,
      text,
      width: width ?? availableWidth,
      ...(height === undefined ? {} : { height }),
      ...(visuals.maxLines === undefined ? {} : { maxLines: visuals.maxLines }),
      style: {
        fontFamily: visuals.fontFamily,
        fontSize: visuals.fontSize,
        minFontSize: visuals.minFontSize,
        fontWeight: visuals.fontWeight,
        italic: visuals.italic,
        lineHeight: visuals.lineHeight,
        letterSpacing: visuals.letterSpacing,
        overflow: visuals.overflow,
        horizontalSafety: node.theme.textMetrics.horizontalSafety,
        verticalSafety: node.theme.textMetrics.verticalSafety,
      },
    });
    return {
      width: clamp(width ?? Math.min(availableWidth, measured.width), minWidth, maxWidth),
      height: clamp(height ?? measured.height, minHeight, maxHeight),
    };
  }

  if (node.type !== "box" && node.type !== "group") {
    return {
      width: clamp(width ?? 0, minWidth, maxWidth),
      height: clamp(height ?? 0, minHeight, maxHeight),
    };
  }

  const padding = resolveEdges(style.padding);
  const direction = style.flexDirection ?? "column";
  const contentWidth = Math.max(0, (width ?? availableWidth) - padding.left - padding.right);
  const contentHeight = Math.max(0, (height ?? availableHeight) - padding.top - padding.bottom);
  const gap = gapFor(style, direction);
  let totalMain = 0;
  let maxCross = 0;
  let count = 0;

  for (const child of node.children.filter((candidate) => candidate.style.position !== "absolute")) {
    const childSize = intrinsicSize(child, contentWidth, contentHeight, textMeasurer);
    const margin = resolveEdges(child.style.margin);
    if (direction === "row") {
      totalMain += childSize.width + margin.left + margin.right;
      maxCross = Math.max(maxCross, childSize.height + margin.top + margin.bottom);
    } else {
      totalMain += childSize.height + margin.top + margin.bottom;
      maxCross = Math.max(maxCross, childSize.width + margin.left + margin.right);
    }
    count += 1;
  }
  if (count > 1) totalMain += gap * (count - 1);

  const naturalWidth = direction === "row" ? totalMain + padding.left + padding.right : maxCross + padding.left + padding.right;
  const naturalHeight = direction === "column" ? totalMain + padding.top + padding.bottom : maxCross + padding.top + padding.bottom;

  return {
    width: clamp(width ?? naturalWidth, minWidth, maxWidth),
    height: clamp(height ?? naturalHeight, minHeight, maxHeight),
  };
}

function distribute(items: FlexItem[], availableMain: number, gap: number): void {
  const totalGap = Math.max(0, items.length - 1) * gap;
  const base = items.reduce(
    (sum, item) => sum + item.baseMain + (item.margin.left + item.margin.right),
    0,
  );
  // Margin contribution is corrected by caller for column orientation.
  let free = availableMain - totalGap - base;
  if (Math.abs(free) < 0.001) return;

  if (free > 0) {
    const growTotal = items.reduce((sum, item) => sum + item.grow, 0);
    if (growTotal <= 0) return;
    for (const item of items) item.main += free * (item.grow / growTotal);
    return;
  }

  const shrinkWeights = items.map((item) => item.shrink * Math.max(1, item.baseMain));
  const shrinkTotal = shrinkWeights.reduce((sum, weight) => sum + weight, 0);
  if (shrinkTotal <= 0) return;
  for (let index = 0; index < items.length; index += 1) {
    const item = items[index];
    const weight = shrinkWeights[index] ?? 0;
    if (item) item.main = Math.max(0, item.main + free * (weight / shrinkTotal));
  }
}

function renderNode(
  node: NormalizedNode,
  frame: Frame,
  textMeasurer: TextMeasurer,
): LayoutNode {
  const children = node.type === "box" || node.type === "group"
    ? layoutChildren(node.children, frame, node.style, textMeasurer)
    : [];
  return decorateLayoutNode(node, frame, children, textMeasurer);
}

function layoutAbsolute(
  node: NormalizedNode,
  parent: Frame,
  textMeasurer: TextMeasurer,
): LayoutNode {
  const style = node.style;
  const intrinsic = intrinsicSize(node, parent.width, parent.height, textMeasurer);
  const width = explicitDimension(style.width, parent.width) ?? intrinsic.width;
  const height = explicitDimension(style.height, parent.height) ?? intrinsic.height;
  const left = explicitDimension(style.left, parent.width);
  const right = explicitDimension(style.right, parent.width);
  const top = explicitDimension(style.top, parent.height);
  const bottom = explicitDimension(style.bottom, parent.height);
  const x = parent.x + (left ?? (right === undefined ? 0 : parent.width - right - width));
  const y = parent.y + (top ?? (bottom === undefined ? 0 : parent.height - bottom - height));
  return renderNode(node, { x, y, width, height }, textMeasurer);
}

function layoutChildren(
  nodes: readonly NormalizedNode[],
  parentFrame: Frame,
  parentStyle: BaseStyle,
  textMeasurer: TextMeasurer,
): LayoutNode[] {
  const content = contentBox(parentFrame, parentStyle);
  const direction = parentStyle.flexDirection ?? "column";
  const gap = gapFor(parentStyle, direction);
  const inFlow = nodes.filter((node) => node.style.position !== "absolute" && node.type !== "connector");
  const absolute = nodes.filter((node) => node.style.position === "absolute" && node.type !== "connector");
  const connectors = nodes.filter((node) => node.type === "connector");
  const mainAvailable = direction === "row" ? content.width : content.height;
  const crossAvailable = direction === "row" ? content.height : content.width;

  const items: FlexItem[] = inFlow.map((node) => {
    const style = node.style;
    const dimensions = axis(style, direction);
    const margin = resolveEdges(style.margin);
    const intrinsic = intrinsicSize(node, content.width, content.height, textMeasurer);
    const intrinsicMain = direction === "row" ? intrinsic.width : intrinsic.height;
    const intrinsicCross = direction === "row" ? intrinsic.height : intrinsic.width;
    const explicitMain = explicitDimension(dimensions.main, mainAvailable)
      ?? explicitDimension(style.flexBasis, mainAvailable);
    const minMain = explicitDimension(dimensions.minMain, mainAvailable);
    const maxMain = explicitDimension(dimensions.maxMain, mainAvailable);
    const minCross = explicitDimension(dimensions.minCross, crossAvailable);
    const maxCross = explicitDimension(dimensions.maxCross, crossAvailable);
    const baseMain = clamp(explicitMain ?? intrinsicMain, minMain, maxMain);
    const explicitCross = explicitDimension(dimensions.cross, crossAvailable);
    const align = alignFor(node, parentStyle);
    const cross = clamp(
      explicitCross ?? (align === "stretch" ? Math.max(0, crossAvailable - (direction === "row" ? margin.top + margin.bottom : margin.left + margin.right)) : intrinsicCross),
      minCross,
      maxCross,
    );
    return {
      node,
      margin,
      baseMain,
      intrinsicCross,
      grow: style.flexGrow ?? 0,
      shrink: style.flexShrink ?? 1,
      main: baseMain,
      cross,
      ...(minMain === undefined ? {} : { minMain }),
      ...(maxMain === undefined ? {} : { maxMain }),
    };
  });

  // Correct base margin accounting for the active main axis.
  const totalBase = items.reduce((sum, item) => {
    const margins = direction === "row"
      ? item.margin.left + item.margin.right
      : item.margin.top + item.margin.bottom;
    return sum + item.baseMain + margins;
  }, 0);
  const totalGap = Math.max(0, items.length - 1) * gap;
  const free = mainAvailable - totalBase - totalGap;
  if (free > 0) {
    const growTotal = items.reduce((sum, item) => sum + item.grow, 0);
    if (growTotal > 0) {
      for (const item of items) item.main += free * (item.grow / growTotal);
    }
  } else if (free < 0) {
    const weights = items.map((item) => item.shrink * Math.max(1, item.baseMain));
    const total = weights.reduce((sum, weight) => sum + weight, 0);
    if (total > 0) {
      for (let index = 0; index < items.length; index += 1) {
        const item = items[index];
        if (item) item.main = Math.max(0, item.main + free * ((weights[index] ?? 0) / total));
      }
    }
  }

  const itemMargins = (item: FlexItem) => direction === "row"
    ? item.margin.left + item.margin.right
    : item.margin.top + item.margin.bottom;
  const usedMainSize = () => items.reduce((sum, item) => sum + item.main + itemMargins(item), 0) + totalGap;
  for (let pass = 0; pass <= items.length; pass += 1) {
    for (const item of items) item.main = clamp(item.main, item.minMain, item.maxMain);
    const leftover = mainAvailable - usedMainSize();
    if (Math.abs(leftover) < 0.001) break;
    if (leftover > 0) {
      const growable = items.filter((item) => item.grow > 0 && (item.maxMain === undefined || item.main < item.maxMain - 0.001));
      const growTotal = growable.reduce((sum, item) => sum + item.grow, 0);
      if (growTotal <= 0) break;
      for (const item of growable) item.main += leftover * (item.grow / growTotal);
      continue;
    }
    const shrinkable = items.filter((item) => item.shrink > 0 && (item.minMain === undefined || item.main > item.minMain + 0.001));
    const weights = shrinkable.map((item) => item.shrink * Math.max(1, item.baseMain));
    const total = weights.reduce((sum, weight) => sum + weight, 0);
    if (total <= 0) break;
    for (let index = 0; index < shrinkable.length; index += 1) {
      const item = shrinkable[index];
      if (item) item.main = Math.max(0, item.main + leftover * ((weights[index] ?? 0) / total));
    }
  }

  const usedMain = items.reduce((sum, item) => {
    const margins = direction === "row"
      ? item.margin.left + item.margin.right
      : item.margin.top + item.margin.bottom;
    return sum + item.main + margins;
  }, 0) + totalGap;
  const remaining = Math.max(0, mainAvailable - usedMain);
  let startOffset = 0;
  let extraGap = 0;
  switch (parentStyle.justifyContent ?? "start") {
    case "center":
      startOffset = remaining / 2;
      break;
    case "end":
      startOffset = remaining;
      break;
    case "space-between":
      extraGap = items.length > 1 ? remaining / (items.length - 1) : 0;
      break;
    case "space-around":
      extraGap = items.length > 0 ? remaining / items.length : 0;
      startOffset = extraGap / 2;
      break;
    case "space-evenly":
      extraGap = items.length > 0 ? remaining / (items.length + 1) : 0;
      startOffset = extraGap;
      break;
    case "start":
      break;
  }

  let cursor = startOffset;
  const output: LayoutNode[] = [];
  for (const item of items) {
    const align = alignFor(item.node, parentStyle);
    const mainBefore = direction === "row" ? item.margin.left : item.margin.top;
    const mainAfter = direction === "row" ? item.margin.right : item.margin.bottom;
    const crossBefore = direction === "row" ? item.margin.top : item.margin.left;
    const crossAfter = direction === "row" ? item.margin.bottom : item.margin.right;
    cursor += mainBefore;
    let crossOffset = crossBefore;
    const availableForCross = Math.max(0, crossAvailable - crossBefore - crossAfter);
    if (align === "center") crossOffset = crossBefore + Math.max(0, availableForCross - item.cross) / 2;
    else if (align === "end") crossOffset = crossBefore + Math.max(0, availableForCross - item.cross);

    const frame: Frame = direction === "row"
      ? { x: content.x + cursor, y: content.y + crossOffset, width: item.main, height: item.cross }
      : { x: content.x + crossOffset, y: content.y + cursor, width: item.cross, height: item.main };
    output.push(renderNode(item.node, frame, textMeasurer));
    cursor += item.main + mainAfter + gap + extraGap;
  }

  for (const node of absolute) output.push(layoutAbsolute(node, content, textMeasurer));
  output.sort((a, b) => (a.style.zIndex ?? 0) - (b.style.zIndex ?? 0));
  // Connectors have no intrinsic box; give them a zero frame at parent origin and
  // append last so they render on top of (after) regular children.
  for (const node of connectors) output.push(renderNode(node, { x: content.x, y: content.y, width: 0, height: 0 }, textMeasurer));
  return output;
}

function layoutSlideNodes(slide: NormalizedSlide, size: NormalizedDeck["size"], textMeasurer: TextMeasurer) {
  const rootFrame: Frame = { x: 0, y: 0, width: size.width, height: size.height };
  return {
    id: slide.id,
    ...(slide.title === undefined ? {} : { title: slide.title }),
    ...(slide.section === undefined ? {} : { section: slide.section }),
    background: slide.background,
    size,
    hidden: slide.hidden,
    ...(slide.notes === undefined ? {} : { notes: slide.notes }),
    ...(slide.source === undefined ? {} : { source: slide.source }),
    nodes: layoutChildren(slide.nodes, rootFrame, slide.style, textMeasurer),
  };
}

function layoutSlide(slide: NormalizedSlide, size: NormalizedDeck["size"], textMeasurer: TextMeasurer) {
  const result = layoutSlideNodes(slide, size, textMeasurer);
  resolveSlideConnectors(result);
  return result;
}

export class StaticLayoutEngine implements LayoutEngine {
  readonly name = "static-flex-alpha";

  layout(deck: NormalizedDeck, textMeasurer: TextMeasurer): LayoutDeck {
    return {
      id: deck.id,
      sourceRevision: deck.sourceRevision,
      metadata: deck.metadata,
      theme: deck.theme,
      compatibility: deck.compatibility,
      size: deck.size,
      slides: deck.slides.map((slide) => layoutSlide(slide, deck.size, textMeasurer)),
    };
  }
}
