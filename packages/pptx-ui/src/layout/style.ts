import {
  textDirection,
  resolveColorToken,
  resolveEdges,
  resolveNumberToken,
  resolveStringToken,
  resolveToken,
  type BaseStyle,
  type ComputedStyle,
  type LayoutNode,
  type NormalizedNode,
  type TextStyle,
  type Theme,
} from "@pptx-ui/core";

export function resolveComputedStyle(style: BaseStyle | TextStyle, theme: Theme): ComputedStyle {
  const output: ComputedStyle = {};
  const passthrough = [
    "width",
    "height",
    "minWidth",
    "maxWidth",
    "minHeight",
    "maxHeight",
    "position",
    "top",
    "right",
    "bottom",
    "left",
    "flexDirection",
    "flexGrow",
    "flexShrink",
    "flexBasis",
    "justifyContent",
    "alignItems",
    "alignSelf",
    "gap",
    "rowGap",
    "columnGap",
    "padding",
    "margin",
    "borderWidth",
    "opacity",
    "rotate",
    "zIndex",
    "allowOverlap",
    "allowOutside",
    "readingOrder",
    "debugLabel",
  ] as const;

  for (const key of passthrough) {
    const value = style[key];
    if (value !== undefined) (output as Record<string, unknown>)[key] = value;
  }
  if (style.backgroundColor !== undefined) {
    output.backgroundColor = resolveColorToken(theme, style.backgroundColor, theme.colors.card);
  }
  if (style.borderColor !== undefined) {
    output.borderColor = resolveColorToken(theme, style.borderColor, theme.colors.border);
  }
  if (style.borderRadius !== undefined) {
    output.borderRadius = resolveNumberToken(theme, style.borderRadius, 0);
  }
  if (style.shadow !== undefined) {
    const resolved = resolveToken(theme, style.shadow);
    if (typeof resolved === "object" && resolved !== null)
      output.shadow = resolved as NonNullable<ComputedStyle["shadow"]>;
  }
  return output;
}

export function resolveTextVisuals(node: NormalizedNode): {
  textWrap: NonNullable<TextStyle["textWrap"]>;
  fontFamily: string;
  fontSize: number;
  minFontSize: number;
  fontWeight: number;
  italic: boolean;
  lineHeight: number;
  letterSpacing: number;
  color: string;
  textAlign: "left" | "center" | "right" | "justify";
  verticalAlign: "top" | "middle" | "bottom";
  maxLines?: number;
  overflow: "error" | "shrink" | "truncate" | "clip";
  textTransform: "none" | "uppercase" | "lowercase";
} {
  const style = node.style as TextStyle;
  const theme = node.theme;
  const result = {
    textWrap: style.textWrap ?? "wrap",
    fontFamily: resolveStringToken(theme, style.fontFamily, theme.fonts.sans),
    fontSize: style.fontSize ?? theme.typography.body.fontSize,
    minFontSize: style.minFontSize ?? theme.textMetrics.defaultMinFontSize,
    fontWeight: style.fontWeight ?? 400,
    italic: style.italic ?? false,
    lineHeight: style.lineHeight ?? 1.25,
    letterSpacing: style.letterSpacing ?? 0,
    color: resolveColorToken(theme, style.color, theme.colors.foreground),
    // Right-to-left paragraphs start at the right edge unless the author says otherwise.
    textAlign: style.textAlign ?? (textDirection(node.text ?? "") === "rtl" ? "right" : "left"),
    verticalAlign: style.verticalAlign ?? "top",
    overflow: style.overflow ?? theme.textMetrics.defaultOverflow,
    textTransform: style.textTransform ?? "none",
  } as const;
  return style.maxLines === undefined ? result : { ...result, maxLines: style.maxLines };
}

export function resolveTable(node: NormalizedNode): NonNullable<LayoutNode["table"]> {
  if (!node.table) throw new Error("Expected a table node.");
  const theme = node.theme;
  const columns = [...node.table.columns];
  const columnCount = Math.max(columns.length, ...node.table.rows.map((row) => row.length));
  while (columns.length < columnCount) columns.push({});
  return {
    columns,
    header: node.table.header,
    ...(node.table.fontSize === undefined ? {} : { fontSize: node.table.fontSize }),
    ...(node.table.headerFill === undefined
      ? {}
      : { headerFill: resolveColorToken(theme, node.table.headerFill, theme.colors.muted) }),
    ...(node.table.headerColor === undefined
      ? {}
      : { headerColor: resolveColorToken(theme, node.table.headerColor, theme.colors.mutedForeground) }),
    ...(node.table.borderColor === undefined
      ? {}
      : { borderColor: resolveColorToken(theme, node.table.borderColor, theme.colors.border) }),
    ...(node.table.borderWidth === undefined ? {} : { borderWidth: node.table.borderWidth }),
    ...(node.table.borders === undefined ? {} : { borders: node.table.borders }),
    ...(node.table.striped === undefined ? {} : { striped: node.table.striped }),
    rows: node.table.rows.map((row) =>
      columns.map((column, index) => {
        const cell = row[index] ?? { text: "" };
        const align = cell.align ?? column.align;
        return {
          text: cell.text,
          ...(align === undefined ? {} : { align }),
          ...(cell.bold === undefined ? {} : { bold: cell.bold }),
          ...(cell.fill === undefined ? {} : { fill: resolveColorToken(theme, cell.fill, theme.colors.card) }),
          ...(cell.color === undefined ? {} : { color: resolveColorToken(theme, cell.color, theme.colors.foreground) }),
        };
      }),
    ),
  };
}

export function resolveChart(node: NormalizedNode): NonNullable<LayoutNode["chart"]> {
  if (!node.chart) throw new Error("Expected a chart node.");
  const palette = [
    node.theme.colors.chart1,
    node.theme.colors.chart2,
    node.theme.colors.chart3,
    node.theme.colors.chart4,
    node.theme.colors.chart5,
  ];
  return {
    kind: node.chart.kind,
    ink: node.theme.colors.foreground,
    gridColor: node.theme.colors.border,
    ...(node.chart.title === undefined ? {} : { title: node.chart.title }),
    categories: node.chart.categories,
    series: node.chart.series.map((series, index) => ({
      name: series.name,
      values: series.values,
      color: resolveColorToken(node.theme, series.color, palette[index] ?? node.theme.colors.primary),
    })),
    showLegend: node.chart.showLegend ?? true,
    legendPos: node.chart.legendPos ?? "b",
    ...(node.chart.stacked === undefined ? {} : { stacked: node.chart.stacked }),
    ...(node.chart.xs === undefined ? {} : { xs: node.chart.xs }),
    ...(node.chart.alt === undefined ? {} : { alt: node.chart.alt }),
  };
}

export function transformText(text: string, transform: "none" | "uppercase" | "lowercase"): string {
  if (transform === "uppercase") return text.toUpperCase();
  if (transform === "lowercase") return text.toLowerCase();
  return text;
}

export function layoutBorder(style: BaseStyle): number {
  return style.borderColor === undefined ? 0 : Math.max(0, style.borderWidth ?? 0);
}

export function contentBox(
  frame: { x: number; y: number; width: number; height: number },
  style: BaseStyle,
): {
  x: number;
  y: number;
  width: number;
  height: number;
} {
  const padding = resolveEdges(style.padding);
  const border = layoutBorder(style);
  return {
    x: frame.x + padding.left + border,
    y: frame.y + padding.top + border,
    width: Math.max(0, frame.width - padding.left - padding.right - 2 * border),
    height: Math.max(0, frame.height - padding.top - padding.bottom - 2 * border),
  };
}
