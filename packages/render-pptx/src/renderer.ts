import { randomUUID } from "node:crypto";
import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import PptxGenJSImport from "pptxgenjs";
import {
  toInches,
  arrowHeadSteps,
  resolveStringToken,
  tableColumnWidths,
  type ConnectorArrow,
  type ConnectorArrowSize,
  type DeckSpec,
  type LayoutDeck,
  type LayoutNode,
  type RenderArtifact,
  type Shadow,
} from "@pptx-ui/core";
import { prepareImage } from "./assets.js";
import { serializeGeneratedPackage } from "./generated-package.js";
import {
  OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION,
  embedDeckSpecInPptx,
  type OwnedSourceEnvelope,
  type OwnedSourceMetadata,
} from "./owned-source.js";

export interface EmbeddedPptxSourceOptions extends OwnedSourceMetadata {
  /** Canonical source document. This must not be the target-derived compile document. */
  readonly document: DeckSpec;
}

export interface RenderPptxOptions {
  outputPath: string;
  cwd?: string;
  compression?: boolean;
  writeManifest?: boolean;
  /** Explicitly opt in to a PPTX UI-owned, recoverable source package. */
  embeddedSource?: EmbeddedPptxSourceOptions;
}

export interface ConvertedAsset {
  readonly nodeId: string;
  readonly source: string;
  readonly mediaType: string;
}

export interface PptxRenderResult {
  readonly artifacts: readonly RenderArtifact[];
  readonly convertedAssets: readonly ConvertedAsset[];
  readonly manifestPath?: string;
  readonly embeddedSource?: Readonly<{
    schemaVersion: typeof OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION;
    revision: string;
    payloadSha256: string;
  }>;
}

type PptxInstance = {
  ShapeType: Record<string, string>;
  ChartType?: Record<string, string>;
  charts?: Record<string, string>;
  defineLayout(options: { name: string; width: number; height: number }): void;
  layout: string;
  author: string;
  company: string;
  subject: string;
  title: string;
  theme: { headFontFace?: string; bodyFontFace?: string };
  lang?: string;
  addSlide(): PptxSlide;
  write(options: { outputType: "uint8array"; compression: boolean }): Promise<Uint8Array>;
};

type PptxSlide = {
  background: { color: string };
  hidden?: boolean;
  addNotes(notes: string): void;
  addShape(type: string, options: Record<string, unknown>): void;
  addText(text: string, options: Record<string, unknown>): void;
  addImage(options: Record<string, unknown>): void;
  addTable(rows: unknown[], options: Record<string, unknown>): void;
  addChart(type: string, data: unknown, options: Record<string, unknown>): void;
};

const PptxConstructor = PptxGenJSImport as unknown as new () => PptxInstance;

function shapeType(pptx: PptxInstance, kind: NonNullable<LayoutNode["shape"]>["kind"]): string {
  const mapping: Record<NonNullable<LayoutNode["shape"]>["kind"], string> = {
    rect: pptx.ShapeType.rect ?? "rect",
    roundRect: pptx.ShapeType.roundRect ?? "roundRect",
    ellipse: pptx.ShapeType.ellipse ?? "ellipse",
    triangle: pptx.ShapeType.triangle ?? "triangle",
    diamond: pptx.ShapeType.diamond ?? "diamond",
    hexagon: pptx.ShapeType.hexagon ?? "hexagon",
    arc: pptx.ShapeType.arc ?? "arc",
    chevron: pptx.ShapeType.chevron ?? "chevron",
  };
  return mapping[kind];
}

function transparency(opacity = 1): number {
  return Math.max(0, Math.min(100, Math.round((1 - opacity) * 100)));
}

function pptxShadow(shadow: Shadow | undefined): Record<string, unknown> | undefined {
  if (!shadow || shadow.opacity <= 0) return undefined;
  return {
    type: "outer",
    color: shadow.color.replace(/^#/, ""),
    opacity: shadow.opacity,
    blur: shadow.blur,
    angle: shadow.angle,
    offset: shadow.distance,
  };
}

function basePosition(node: LayoutNode): { x: number; y: number; w: number; h: number } {
  return {
    x: toInches(node.frame.x),
    y: toInches(node.frame.y),
    w: toInches(node.frame.width),
    h: toInches(node.frame.height),
  };
}

function renderBackground(slide: PptxSlide, node: LayoutNode, pptx: PptxInstance): void {
  const style = node.style;
  if (!style.backgroundColor && !style.borderColor && !style.shadow) return;
  const position = basePosition(node);
  slide.addShape(
    style.borderRadius && style.borderRadius > 0
      ? (pptx.ShapeType.roundRect ?? "roundRect")
      : (pptx.ShapeType.rect ?? "rect"),
    {
      ...position,
      objectName: `${node.id}__surface`,
      fill: style.backgroundColor
        ? { color: style.backgroundColor, transparency: transparency(style.opacity) }
        : { color: "FFFFFF", transparency: 100 },
      line:
        style.borderColor && (style.borderWidth ?? 0) > 0
          ? { color: style.borderColor, width: style.borderWidth }
          : { color: "FFFFFF", transparency: 100 },
      ...(pptxShadow(style.shadow) === undefined ? {} : { shadow: pptxShadow(style.shadow) }),
      ...(style.rotate === undefined ? {} : { rotate: style.rotate }),
    },
  );
}

function renderText(slide: PptxSlide, node: LayoutNode, language: string): void {
  if (!node.text) return;
  const text = node.text;
  // A single line sized to its content has no spare width for viewer font
  // differences. Prevent a second line break in that native text box.
  const intrinsicLine =
    (node.style.width === undefined || node.style.width === "auto") &&
    text.lines.length === 1 &&
    Math.fround(node.frame.width) === Math.fround(text.naturalWidth);
  const singleLine = text.lines.length === 1 && !text.overflowed && text.maxLines === 1;
  slide.addText(text.lines.join("\n"), {
    ...basePosition(node),
    objectName: node.id,
    altText: node.role ? `${node.role}: ${text.text}` : text.text,
    fontFace: text.fontFamily,
    fontSize: text.fontSize,
    bold: text.fontWeight >= 600,
    italic: text.italic,
    color: text.color,
    align: text.textAlign,
    valign: text.verticalAlign,
    margin: 0,
    fit: "none",
    wrap: !(intrinsicLine || singleLine),
    isTextBox: true,
    lineSpacing: text.fontSize * text.lineHeight,
    charSpacing: text.letterSpacing,
    lang: language,
    transparency: transparency(node.style.opacity),
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
  });
}

function renderShape(slide: PptxSlide, node: LayoutNode, pptx: PptxInstance): void {
  if (!node.shape) return;
  slide.addShape(shapeType(pptx, node.shape.kind), {
    ...basePosition(node),
    objectName: node.id,
    fill: node.shape.fill
      ? { color: node.shape.fill, transparency: transparency(node.style.opacity) }
      : { color: "FFFFFF", transparency: 100 },
    line:
      node.shape.stroke && node.shape.strokeWidth > 0
        ? { color: node.shape.stroke, width: node.shape.strokeWidth }
        : { color: "FFFFFF", transparency: 100 },
    ...(pptxShadow(node.style.shadow) === undefined ? {} : { shadow: pptxShadow(node.style.shadow) }),
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
  });
}

function renderLine(slide: PptxSlide, node: LayoutNode, pptx: PptxInstance): void {
  if (!node.line) return;
  const dashMap = { solid: "solid", dash: "dash", dot: "sysDot" } as const;
  slide.addShape(pptx.ShapeType.line ?? "line", {
    ...basePosition(node),
    objectName: node.id,
    line: {
      color: node.line.color,
      width: node.line.width,
      dashType: dashMap[node.line.dash],
      ...lineEnds(node.line.beginArrow, node.line.endArrow, node.line.arrowSize),
      transparency: transparency(node.style.opacity),
    },
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
  });
}

function labelColor(deck: LayoutDeck, value: string): string {
  return resolveStringToken(deck.theme, value, value).replace(/^#/, "").toUpperCase();
}

const ARROW_SIZE = { sm: "sm", md: "med", lg: "lg" } as const;

/**
 * PptxGenJS writes `<a:headEnd type="…"/>` with no size, which PowerPoint
 * draws at medium. It interpolates the type verbatim, so the size attributes
 * ride along inside the value. Kinds and sizes are closed enums, never user text.
 */
function lineEnds(
  begin: ConnectorArrow,
  end: ConnectorArrow,
  size: ConnectorArrowSize,
): { beginArrowType?: never; endArrowType?: never } {
  const value = (kind: ConnectorArrow) => {
    if (kind === "none") return undefined;
    const steps = arrowHeadSteps(kind, size);
    return `${kind}" w="${ARROW_SIZE[steps.width]}" len="${ARROW_SIZE[steps.length]}`;
  };
  const head = value(begin);
  const tail = value(end);
  return {
    ...(head === undefined ? {} : { beginArrowType: head }),
    ...(tail === undefined ? {} : { endArrowType: tail }),
  } as { beginArrowType?: never; endArrowType?: never };
}

/**
 * Connectors arrive from layout with a routed, slide-absolute path. A
 * connector without one was unresolvable at layout time (CONN002 surfaced
 * there); renderers skip it. A straight path is a native line; anything with a
 * bend or curve is one custom-geometry shape, so the whole connector selects,
 * moves and restyles as a single object with one pair of arrowheads.
 */
function renderConnector(slide: PptxSlide, node: LayoutNode, deck: LayoutDeck, pptx: PptxInstance): void {
  const connector = node.connector;
  if (
    !connector ||
    connector.x1 === undefined ||
    connector.y1 === undefined ||
    connector.x2 === undefined ||
    connector.y2 === undefined
  )
    return;
  const dashMap = { solid: "solid", dash: "dash", dot: "sysDot" } as const;
  const color = resolveStringToken(deck.theme, connector.color, deck.theme.colors.mutedForeground)
    .replace(/^#/, "")
    .toUpperCase();
  const line = {
    color,
    width: connector.width,
    dashType: dashMap[connector.dash ?? "solid"],
    ...lineEnds(connector.beginArrow, connector.endArrow, connector.arrowSize),
  };
  const path = connector.path ?? [
    { op: "move" as const, x: connector.x1, y: connector.y1 },
    { op: "line" as const, x: connector.x2, y: connector.y2 },
  ];
  const start = { x: connector.x1, y: connector.y1 };
  const end = { x: connector.x2, y: connector.y2 };
  if (path.length === 2 && path[1]?.op === "line") {
    slide.addShape(pptx.ShapeType.line ?? "line", {
      objectName: node.id,
      x: toInches(Math.min(start.x, end.x)),
      y: toInches(Math.min(start.y, end.y)),
      w: toInches(Math.abs(end.x - start.x)),
      h: toInches(Math.abs(end.y - start.y)),
      flipH: end.x < start.x,
      flipV: end.y < start.y,
      line,
    });
  } else {
    const xs: number[] = [];
    const ys: number[] = [];
    for (const command of path) {
      xs.push(command.x);
      ys.push(command.y);
      if (command.op === "quad") {
        xs.push(command.cx);
        ys.push(command.cy);
      }
      if (command.op === "cubic") {
        xs.push(command.c1x, command.c2x);
        ys.push(command.c1y, command.c2y);
      }
    }
    const left = Math.min(...xs);
    const top = Math.min(...ys);
    // A zero-size path box divides by zero in viewers; keep at least a hairline.
    const width = Math.max(0.5, Math.max(...xs) - left);
    const height = Math.max(0.5, Math.max(...ys) - top);
    const local = (x: number, y: number) => ({ x: toInches(x - left), y: toInches(y - top) });
    const points = path.map((command) => {
      switch (command.op) {
        case "move":
          return { ...local(command.x, command.y), moveTo: true };
        case "line":
          return local(command.x, command.y);
        case "quad": {
          const control = local(command.cx, command.cy);
          return {
            ...local(command.x, command.y),
            curve: { type: "quadratic" as const, x1: control.x, y1: control.y },
          };
        }
        case "cubic": {
          const c1 = local(command.c1x, command.c1y);
          const c2 = local(command.c2x, command.c2y);
          return {
            ...local(command.x, command.y),
            curve: { type: "cubic" as const, x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y },
          };
        }
      }
    });
    slide.addShape(pptx.ShapeType.custGeom ?? "custGeom", {
      objectName: node.id,
      x: toInches(left),
      y: toInches(top),
      w: toInches(width),
      h: toInches(height),
      points,
      line,
    } as Parameters<PptxSlide["addShape"]>[1]);
  }
  const points = [start, end];
  if (connector.label !== undefined && connector.label !== "") {
    // Layout centers the label halfway along the routed path.
    const anchor = connector.labelPoint ?? {
      x: ((points[0]?.x ?? 0) + (points[points.length - 1]?.x ?? 0)) / 2,
      y: ((points[0]?.y ?? 0) + (points[points.length - 1]?.y ?? 0)) / 2,
    };
    if (anchor) {
      // A white pill so the line never runs through the text, sized from an
      // average glyph width at 10pt (the HTML and PNG previews match it).
      const labelWidth = connector.label.length * 5.6 + 16;
      slide.addText(connector.label, {
        x: toInches(anchor.x - labelWidth / 2),
        y: toInches(anchor.y - 9),
        w: toInches(labelWidth),
        h: toInches(18),
        objectName: `${node.id}__label`,
        align: "center",
        valign: "middle",
        fontSize: 10,
        bold: true,
        margin: 0,
        isTextBox: true,
        fit: "none",
        shape: pptx.ShapeType.roundRect,
        rectRadius: toInches(9),
        fill: { color: labelColor(deck, deck.theme.colors.background) },
        line: { color: labelColor(deck, deck.theme.colors.border), width: 0.75 },
        color: labelColor(deck, deck.theme.colors.mutedForeground),
        lang: deck.metadata.language,
      });
    }
  }
}

async function renderImage(
  slide: PptxSlide,
  node: LayoutNode,
  deck: LayoutDeck,
  cwd: string,
  convertedAssets: ConvertedAsset[],
): Promise<void> {
  if (!node.image) return;
  const prepared = await prepareImage(node.image.src, node.image.exportAs, deck.compatibility, cwd);
  if (prepared.converted) {
    convertedAssets.push({ nodeId: node.id, source: prepared.manifestSource, mediaType: prepared.mediaType });
  }
  const position = basePosition(node);
  const aspect = prepared.width / prepared.height;
  if (node.image.fit === "contain") {
    const width = Math.min(position.w, position.h * aspect);
    const height = width / aspect;
    position.x += (position.w - width) / 2;
    position.y += (position.h - height) / 2;
    position.w = width;
    position.h = height;
  }
  // PptxGenJS takes the source aspect from w/h, and the crop box from sizing.
  const cover =
    node.image.fit === "cover" && position.w > 0 && position.h > 0
      ? { w: Math.min(1, aspect), h: Math.min(1, 1 / aspect), sizing: { type: "cover", w: position.w, h: position.h } }
      : {};
  slide.addImage({
    ...position,
    ...(prepared.path ? { path: prepared.path } : { data: prepared.data ?? "" }),
    objectName: node.id,
    altText: node.image.alt,
    transparency: transparency(node.style.opacity),
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
    ...cover,
  });
}

async function renderNode(
  slide: PptxSlide,
  node: LayoutNode,
  pptx: PptxInstance,
  deck: LayoutDeck,
  cwd: string,
  convertedAssets: ConvertedAsset[],
  marker: string,
): Promise<void> {
  const groupOpacity = node.children.length > 0 ? (node.style.opacity ?? 1) : 1;
  if (groupOpacity !== 1) {
    slide.addShape("rect", { objectName: `${marker}start:${groupOpacity}:${node.id}`, x: 0, y: 0, w: 1, h: 1 });
    node = { ...node, style: { ...node.style, opacity: 1 } };
  }
  renderBackground(slide, node, pptx);
  if (node.type === "text") renderText(slide, node, deck.metadata.language);
  else if (node.type === "shape") renderShape(slide, node, pptx);
  else if (node.type === "line") renderLine(slide, node, pptx);
  else if (node.type === "image") await renderImage(slide, node, deck, cwd, convertedAssets);
  else if (node.type === "table") renderTable(slide, node, deck);
  else if (node.type === "chart") renderChart(slide, node, pptx, deck);
  else if (node.type === "connector") renderConnector(slide, node, deck, pptx);
  // Child frames are slide-relative, including inside native opacity groups.
  for (const child of node.children) await renderNode(slide, child, pptx, deck, cwd, convertedAssets, marker);
  if (groupOpacity !== 1) slide.addShape("rect", { objectName: marker + "end", x: 0, y: 0, w: 1, h: 1 });
}

function cellText(cell: { text: string }): string {
  return cell.text;
}

function renderTable(slide: PptxSlide, node: LayoutNode, deck: LayoutDeck): void {
  const table = node.table;
  if (!table) return;
  const borders = table.borders ?? "rows";
  const borderColor = String(table.borderColor ?? deck.theme.colors.border).replace(/^#/, "");
  const borderWidth = table.borderWidth ?? 0.75;
  const filledHeader = table.headerFill !== undefined;
  const headerColor = table.headerColor ?? deck.theme.colors.mutedForeground;
  const none = { type: "none" as const };
  const line = (pt: number) => ({ type: "solid" as const, pt, color: borderColor });
  // pptxgenjs cell borders are [top, right, bottom, left].
  const cellBorder = (bottomPt: number | undefined) =>
    borders === "grid"
      ? [line(borderWidth), line(borderWidth), line(borderWidth), line(borderWidth)]
      : borders === "rows" && bottomPt !== undefined
        ? [none, none, line(bottomPt), none]
        : [none, none, none, none];
  const headerRow =
    table.header && table.columns.some((column) => column.header)
      ? [
          table.columns.map((column) => ({
            text: column.header ?? "",
            options: {
              bold: true,
              ...(filledHeader ? { fill: { color: String(table.headerFill).replace(/^#/, "") } } : {}),
              color: String(headerColor).replace(/^#/, ""),
              align: column.align ?? "left",
              border: cellBorder(filledHeader ? borderWidth : Math.max(1.25, borderWidth * 2)),
            },
          })),
        ]
      : [];
  const stripe = String(deck.theme.colors.muted).replace(/^#/, "");
  const body = table.rows.map((row, rowIndex) =>
    row.map((cell) => {
      const fill = cell.fill ?? (table.striped && rowIndex % 2 === 1 ? stripe : undefined);
      return {
        text: cellText(cell),
        options: {
          ...(cell.bold === undefined ? {} : { bold: cell.bold }),
          ...(cell.align === undefined ? {} : { align: cell.align }),
          ...(fill === undefined ? {} : { fill: { color: String(fill).replace(/^#/, "") } }),
          ...(cell.color === undefined ? {} : { color: String(cell.color).replace(/^#/, "") }),
          border: cellBorder(rowIndex === table.rows.length - 1 ? undefined : borderWidth),
        },
      };
    }),
  );
  // Shared with the previews: declared widths are points, undeclared columns
  // share the rest, and the grid is scaled to fill the laid-out frame.
  const columnCount = Math.max(table.columns.length, ...table.rows.map((row) => row.length));
  const colW =
    columnCount > 0
      ? tableColumnWidths(table.columns, columnCount, node.frame.width).map((value) => toInches(value))
      : undefined;
  const rowCount = headerRow.length + body.length;
  slide.addTable([...headerRow, ...body], {
    ...basePosition(node),
    objectName: node.id,
    align: "left",
    valign: "middle",
    margin: [4, 12, 4, 12],
    fontFace: deck.theme.fonts.sans,
    fontSize: table.fontSize ?? 12,
    color: deck.theme.colors.foreground,
    ...(rowCount > 0 ? { rowH: toInches(node.frame.height / rowCount) } : {}),
    ...(colW === undefined ? {} : { colW }),
  });
}

function chartType(pptx: PptxInstance, kind: NonNullable<LayoutNode["chart"]>["kind"]): string {
  // pptxgenjs ships area/doughnut/scatter natively (ChartType enum verified in
  // node_modules), so every ChartKind maps to a real native chart part.
  const key = kind;
  return pptx.ChartType?.[key] ?? pptx.charts?.[key.toUpperCase()] ?? pptx.charts?.[key] ?? key;
}

function renderChart(slide: PptxSlide, node: LayoutNode, pptx: PptxInstance, deck: LayoutDeck): void {
  const chart = node.chart;
  if (!chart) return;
  const chartColors = chart.series
    .map(
      (series, index) =>
        series.color ??
        [
          deck.theme.colors.chart1,
          deck.theme.colors.chart2,
          deck.theme.colors.chart3,
          deck.theme.colors.chart4,
          deck.theme.colors.chart5,
        ][index] ??
        deck.theme.colors.primary,
    )
    .map((value) => value.replace(/^#/, "").toUpperCase());
  const themePalette = [
    deck.theme.colors.chart1,
    deck.theme.colors.chart2,
    deck.theme.colors.chart3,
    deck.theme.colors.chart4,
    deck.theme.colors.chart5,
  ]
    .filter((value): value is string => typeof value === "string" && value.length > 0)
    .map((value) => value.replace(/^#/, "").toUpperCase());
  if (themePalette.length === 0) themePalette.push(...chartColors);

  // Scatter consumes XY pairs: pptxgenjs treats entry 0 as the shared X values
  // (xs when provided, zero-based indices otherwise) and entries 1..n as Y series.
  if (chart.kind === "scatter") {
    const xValues = chart.xs ?? chart.series[0]?.values.map((_, index) => index) ?? [];
    slide.addChart(
      chartType(pptx, "scatter"),
      [
        { name: "X-Axis", values: xValues },
        ...chart.series.map((series) => ({ name: series.name, values: series.values })),
      ],
      {
        ...basePosition(node),
        objectName: node.id,
        showTitle: Boolean(chart.title),
        ...(chart.title === undefined ? {} : { title: chart.title }),
        showLegend: chart.showLegend ?? true,
        legendPos: chart.legendPos ?? "b",
        // Markers-only styling: no connecting line between points.
        lineSize: 0,
        lineDataSymbol: "circle",
        chartColors,
      },
    );
    return;
  }

  const data = chart.series.map((series) => ({
    name: series.name,
    labels: chart.categories,
    values: series.values,
  }));
  slide.addChart(chartType(pptx, chart.kind), data, {
    ...basePosition(node),
    objectName: node.id,
    showTitle: Boolean(chart.title),
    ...(chart.title === undefined ? {} : { title: chart.title }),
    showLegend: chart.showLegend ?? true,
    legendPos: chart.legendPos ?? "b",
    // pptxgenjs emits <c:grouping val="stacked"/> + overlap 100 for bar AND area
    // when barGrouping is "stacked"; clustered remains the default otherwise.
    ...((chart.kind === "bar" || chart.kind === "area") && chart.stacked ? { barGrouping: "stacked" } : {}),
    // PptxGenJS picks a random existing color when it runs out of slice colors.
    // Slices are categories, so they take the theme chart palette in order (the HTML preview matches).
    chartColors:
      chart.kind === "pie" || chart.kind === "doughnut"
        ? chart.categories.map((_, index) => themePalette[index % themePalette.length]!)
        : chartColors,
  });
}

/** Ids of every Line and Connector, whose strokes get round caps and joins. */
function strokedLineIds(deck: LayoutDeck): Set<string> {
  const ids = new Set<string>();
  const visit = (nodes: readonly LayoutNode[]): void => {
    for (const node of nodes) {
      if (node.type === "connector" || node.type === "line") ids.add(node.id);
      visit(node.children);
    }
  };
  for (const slide of deck.slides) visit(slide.nodes);
  return ids;
}

export const PPTX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

export type PptxBytesOptions = Pick<RenderPptxOptions, "cwd" | "compression" | "embeddedSource">;
export interface PptxBytesResult extends Pick<PptxRenderResult, "convertedAssets" | "embeddedSource"> {
  readonly bytes: Uint8Array<ArrayBuffer>;
  readonly mediaType: typeof PPTX_MEDIA_TYPE;
}

export async function renderPptxBytes(deck: LayoutDeck, options: PptxBytesOptions = {}): Promise<PptxBytesResult> {
  const pptx = new PptxConstructor();
  const layoutName = "PPTX_UI_CUSTOM";
  pptx.defineLayout({ name: layoutName, width: toInches(deck.size.width), height: toInches(deck.size.height) });
  pptx.layout = layoutName;
  pptx.author = deck.metadata.author ?? "PPTX UI";
  pptx.company = deck.metadata.company ?? "";
  pptx.subject = deck.metadata.subject ?? "";
  pptx.title = deck.metadata.title ?? "Untitled presentation";
  pptx.lang = deck.metadata.language;
  pptx.theme = {
    headFontFace: deck.theme.fonts.display,
    bodyFontFace: deck.theme.fonts.sans,
  };

  const convertedAssets: ConvertedAsset[] = [];
  const marker = randomUUID();
  const cwd = options.cwd ? resolve(options.cwd) : process.cwd();
  for (const layoutSlide of deck.slides) {
    const slide = pptx.addSlide();
    slide.background = { color: layoutSlide.background };
    if (layoutSlide.hidden) slide.hidden = true;
    if (layoutSlide.notes) slide.addNotes(layoutSlide.notes);
    for (const node of layoutSlide.nodes) await renderNode(slide, node, pptx, deck, cwd, convertedAssets, marker);
  }

  let bytes = await pptx.write({ outputType: "uint8array", compression: false });
  let embeddedEnvelope: OwnedSourceEnvelope | undefined;
  if (options.embeddedSource !== undefined) {
    const { document, ...metadata } = options.embeddedSource;
    const embedded = await embedDeckSpecInPptx(bytes, document, metadata);
    bytes = embedded.bytes;
    embeddedEnvelope = embedded.envelope;
  }
  return {
    mediaType: PPTX_MEDIA_TYPE,
    bytes: await serializeGeneratedPackage(bytes, options.compression ?? true, strokedLineIds(deck), marker),
    convertedAssets,
    ...(embeddedEnvelope === undefined
      ? {}
      : {
          embeddedSource: Object.freeze({
            schemaVersion: embeddedEnvelope.schemaVersion,
            revision: embeddedEnvelope.revision,
            payloadSha256: embeddedEnvelope.payloadSha256,
          }),
        }),
  };
}

export async function renderPptx(deck: LayoutDeck, options: RenderPptxOptions): Promise<PptxRenderResult> {
  const outputPath = resolve(options.outputPath);
  await mkdir(dirname(outputPath), { recursive: true });
  const { bytes, convertedAssets, embeddedSource } = await renderPptxBytes(deck, options);
  await writeFile(outputPath, bytes);
  const artifacts: RenderArtifact[] = [{ path: outputPath, mediaType: PPTX_MEDIA_TYPE }];

  let manifestPath: string | undefined;
  if (options.writeManifest !== false) {
    manifestPath = outputPath.replace(/\.pptx$/iu, "") + ".manifest.json";
    const manifest = {
      format: "pptx-ui-manifest/v0.1",
      deckId: deck.id,
      sourceRevision: deck.sourceRevision,
      ...(embeddedSource === undefined
        ? {}
        : {
            embeddedSource: true,
            embeddedSourceSchemaVersion: embeddedSource.schemaVersion,
            embeddedSourceRevision: embeddedSource.revision,
            embeddedSourcePayloadSha256: embeddedSource.payloadSha256,
          }),
      compatibility: deck.compatibility,
      size: deck.size,
      convertedAssets,
      rendererConformance: {
        matrix: "pptx-ui-renderer-conformance/v1",
        sourceOfTruth: "LayoutDeck",
      },
      slides: deck.slides.map((slide) => ({
        id: slide.id,
        ...(slide.title === undefined ? {} : { title: slide.title }),
        hidden: slide.hidden,
        hasNotes: Boolean(slide.notes),
        ...previewFidelity(slide.hidden || slide.notes ? ["native-slide-state"] : []),
        nodes: flattenManifestNodes(slide.nodes),
      })),
    };
    await writeFile(manifestPath, `${JSON.stringify(manifest, null, 2)}\n`, "utf8");
    artifacts.push({ path: manifestPath, mediaType: "application/json" });
  }

  return {
    artifacts,
    convertedAssets,
    ...(manifestPath === undefined ? {} : { manifestPath }),
    ...(embeddedSource === undefined ? {} : { embeddedSource }),
  };
}

type PreviewFidelity = {
  previewFidelity: "preview-equivalent" | "native-approximate";
  previewApproximations?: string[];
};

function previewFidelity(reasons: string[]): PreviewFidelity {
  return reasons.length === 0
    ? { previewFidelity: "preview-equivalent" }
    : { previewFidelity: "native-approximate", previewApproximations: reasons };
}

function nodeApproximationReasons(node: LayoutNode): string[] {
  const reasons: string[] = [];
  const groupOpacity = node.children.length ? (node.style.opacity ?? 1) : 1;
  if ((node.style.borderRadius ?? 0) > 0 || node.style.shadow || (groupOpacity > 0 && groupOpacity < 1))
    reasons.push("surface-effects");
  if (node.text) reasons.push("viewer-text-metrics");
  if (node.image) reasons.push("image-fit");
  if (node.table) reasons.push("native-table");
  if (node.chart) reasons.push("native-chart");
  return reasons;
}

type ManifestNode = {
  id: string;
  type: string;
  role?: string;
  frame: LayoutNode["frame"];
} & PreviewFidelity;

function flattenManifestNodes(nodes: readonly LayoutNode[]): ManifestNode[] {
  const result: ManifestNode[] = [];
  for (const node of nodes) {
    result.push({
      id: node.id,
      type: node.type,
      ...(node.role ? { role: node.role } : {}),
      frame: node.frame,
      ...previewFidelity(nodeApproximationReasons(node)),
    });
    result.push(...flattenManifestNodes(node.children));
  }
  return result;
}
