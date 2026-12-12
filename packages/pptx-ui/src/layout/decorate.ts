import {
  textDirection,
  resolveColorToken,
  resolveEdges,
  type ComputedText,
  type Frame,
  type LayoutNode,
  type NormalizedNode,
  type TextMeasurer,
} from "@pptx-ui/core";
import {
  layoutBorder,
  resolveChart,
  resolveComputedStyle,
  resolveTable,
  resolveRichText,
  resolveTextVisuals,
  textMeasureRequest,
  transformText,
} from "./style.js";

function computeText(node: NormalizedNode, frame: Frame, textMeasurer: TextMeasurer): ComputedText {
  const visuals = resolveTextVisuals(node);
  const text = transformText(node.text ?? "", visuals.textTransform);
  const padding = resolveEdges(node.style.padding);
  const border = layoutBorder(node.style);
  const measured = textMeasurer.measure(
    textMeasureRequest(node, visuals, textMeasurer, {
      width: Math.max(0, frame.width - padding.left - padding.right - 2 * border),
      height: Math.max(0, frame.height - padding.top - padding.bottom - 2 * border),
    }),
  );
  const rich = resolveRichText(node, visuals, textMeasurer);
  return {
    text,
    lines: measured.lines,
    ...(rich === undefined
      ? {}
      : {
          paragraphs: rich.paragraphs,
          paragraphGap: rich.paragraphGap,
          lineRuns:
            measured.lineRuns ??
            // A measurer without rich support: one segment per line in the first run's style.
            measured.lines.map((line, index) => ({
              paragraph: 0,
              first: index === 0,
              segments: [{ run: 0, text: line }],
            })),
        }),
    ...(visuals.textWrap === "balance" ||
    visuals.overflow === "clip" ||
    measured.truncated ||
    (visuals.maxLines !== undefined && measured.lines.length >= visuals.maxLines)
      ? { lockLines: true }
      : {}),
    ...(visuals.maxLines === undefined ? {} : { maxLines: visuals.maxLines }),
    fontFamily: visuals.fontFamily,
    fontSize: measured.fontSize,
    fontWeight: visuals.fontWeight,
    italic: visuals.italic,
    lineHeight: visuals.lineHeight,
    letterSpacing: visuals.letterSpacing,
    color: visuals.color,
    ...(visuals.colorOpacity === undefined ? {} : { colorOpacity: visuals.colorOpacity }),
    textAlign: visuals.textAlign,
    verticalAlign: visuals.verticalAlign,
    ...(textDirection(text) === "rtl" ? { direction: "rtl" as const } : {}),
    overflowed: measured.overflowed,
    truncated: measured.truncated,
    naturalWidth: measured.width,
    naturalHeight: measured.height,
    fontFamilyRequested: visuals.fontFamily,
    ...(measured.fontFamilyUsed === undefined ? {} : { fontFamilyUsed: measured.fontFamilyUsed }),
    ...(measured.fontSubstituted === undefined ? {} : { fontSubstituted: measured.fontSubstituted }),
    ...(measured.fontMissing === undefined ? {} : { fontMissing: measured.fontMissing }),
  };
}

/**
 * Complete the non-geometric LayoutNode contract shared by every layout engine.
 * Engines own frames and child geometry; this module owns resolved semantics.
 */
export function decorateLayoutNode(
  node: NormalizedNode,
  frame: Frame,
  children: LayoutNode[],
  textMeasurer: TextMeasurer,
): LayoutNode {
  const computedStyle = resolveComputedStyle(node.style, node.theme);
  const result: LayoutNode = {
    id: node.id,
    type: node.type,
    ...(node.role === undefined ? {} : { role: node.role }),
    ...(node.source === undefined ? {} : { source: node.source }),
    frame,
    style: computedStyle,
    children,
  };

  if (node.type === "text") {
    result.text = computeText(node, frame, textMeasurer);
  } else if (node.type === "shape") {
    result.shape = {
      kind: node.shape?.kind ?? "rect",
      ...(node.shape?.fill === undefined
        ? computedStyle.backgroundColor === undefined
          ? {}
          : { fill: computedStyle.backgroundColor }
        : { fill: resolveColorToken(node.theme, node.shape.fill, node.theme.colors.primary) }),
      ...(node.shape?.stroke === undefined
        ? computedStyle.borderColor === undefined
          ? {}
          : { stroke: computedStyle.borderColor }
        : { stroke: resolveColorToken(node.theme, node.shape.stroke, node.theme.colors.border) }),
      strokeWidth: node.shape?.strokeWidth ?? computedStyle.borderWidth ?? 0,
    };
  } else if (node.type === "line") {
    result.line = {
      color: resolveColorToken(node.theme, node.line?.color, node.theme.colors.foreground),
      width: node.line?.width ?? 1,
      dash: node.line?.dash ?? "solid",
      beginArrow: node.line?.beginArrow ?? "none",
      endArrow: node.line?.endArrow ?? "none",
      arrowSize: node.line?.arrowSize ?? "md",
    };
  } else if (node.type === "image" && node.image) {
    result.image = {
      src: node.image.src,
      alt: node.image.alt,
      ...(node.image.decorative === true ? { decorative: true } : {}),
      fit: node.image.fit ?? "cover",
      exportAs: node.image.exportAs ?? "safe-raster",
      ...(node.image.integrity === undefined ? {} : { integrity: node.image.integrity }),
    };
  } else if (node.type === "table" && node.table) {
    result.table = resolveTable(node);
  } else if (node.type === "chart" && node.chart) {
    result.chart = resolveChart(node);
  } else if (node.type === "connector" && node.connector) {
    // Geometry (x1..y2/waypoints) is resolved post-layout by resolveSlideConnectors.
    result.connector = { ...node.connector };
  }

  return result;
}
