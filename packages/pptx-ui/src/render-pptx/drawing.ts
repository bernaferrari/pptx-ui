import PptxGenJSImport from "pptxgenjs";
import {
  chartSummary,
  exportFontFamily,
  slideAccessibility,
  toInches,
  arrowHeadSteps,
  shapeArc,
  resolveEdges,
  resolveStringToken,
  tableColumnWidths,
  type ConnectorArrow,
  type ConnectorArrowSize,
  type LayoutDeck,
  type LayoutNode,
  type Shadow,
} from "@pptx-ui/core";
import type { prepareImage as nodeImage } from "./assets.js";
import type { ConvertedAsset } from "./renderer.js";
type ImageResolver = (
  src: string,
  exportAs: Parameters<typeof nodeImage>[1],
  compatibility: LayoutDeck["compatibility"],
) => ReturnType<typeof nodeImage>;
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
  addSection(options: { title: string }): void;
  addSlide(options?: { sectionTitle: string }): PptxSlide;
  write(options: { outputType: "uint8array"; compression: boolean }): Promise<Uint8Array>;
};

type PptxSlide = {
  background: { color: string };
  hidden?: boolean;
  addNotes(notes: string): void;
  addShape(type: string, options: Record<string, unknown>): void;
  addText(text: string | { text: string; options: Record<string, unknown> }[], options: Record<string, unknown>): void;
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

function transparency(opacity = 1, paint = 1): number {
  return Math.max(0, Math.min(100, Math.round((1 - opacity * paint) * 100)));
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

function xmlAttribute(value: string): string {
  return value.replaceAll("&", "&amp;").replaceAll('"', "&quot;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}

function cornerRadius(node: LayoutNode, fallback = 0): number {
  return toInches(
    Math.max(0, Math.min(node.style.borderRadius ?? fallback, node.frame.width / 2, node.frame.height / 2)),
  );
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
      rectRadius: cornerRadius(node),
      fill: style.backgroundColor
        ? { color: style.backgroundColor, transparency: transparency(style.opacity, style.backgroundOpacity) }
        : { color: "FFFFFF", transparency: 100 },
      line:
        style.borderColor && (style.borderWidth ?? 0) > 0
          ? {
              color: style.borderColor,
              width: style.borderWidth,
              transparency: transparency(style.opacity, style.borderOpacity),
            }
          : { color: "FFFFFF", transparency: 100 },
      ...(pptxShadow(style.shadow) === undefined ? {} : { shadow: pptxShadow(style.shadow) }),
      ...(style.rotate === undefined ? {} : { rotate: style.rotate }),
    },
  );
}

type TextRunObject = { text: string; options: Record<string, unknown> };

/**
 * Native runs for rich text. Every run states its full formatting because
 * PptxGenJS lets truthy shape-level options overwrite falsy run values. Each
 * paragraph ends with `breakLine`; a forced or locked line break inside a
 * paragraph is a soft break, so a list item keeps one marker.
 */
function richTextRuns(node: LayoutNode): TextRunObject[] {
  const text = node.text!;
  const paragraphs = text.paragraphs ?? [];
  const objects: TextRunObject[] = [];
  const chunksFor = (index: number): { run: number; text: string }[][] => {
    if (text.lockLines && text.lineRuns) {
      return text.lineRuns.filter((line) => line.paragraph === index).map((line) => line.segments);
    }
    const chunks: { run: number; text: string }[][] = [[]];
    paragraphs[index]!.runs.forEach((run, runIndex) => {
      run.text.split("\n").forEach((piece, pieceIndex) => {
        if (pieceIndex > 0) chunks.push([]);
        chunks[chunks.length - 1]!.push({ run: runIndex, text: piece });
      });
    });
    return chunks;
  };
  paragraphs.forEach((paragraph, index) => {
    const start = objects.length;
    chunksFor(index).forEach((chunk, chunkIndex) => {
      const pieces = chunk.length > 0 ? chunk : [{ run: 0, text: "" }];
      pieces.forEach((piece, pieceIndex) => {
        const run = paragraph.runs[piece.run] ?? paragraph.runs[0]!;
        objects.push({
          text: piece.text,
          options: {
            fontFace: xmlAttribute(exportFontFamily(run.fontFamily)),
            bold: run.fontWeight >= 600,
            italic: run.italic,
            color: run.color,
            transparency: transparency(node.style.opacity, run.colorOpacity),
            underline: { style: run.underline ? "sng" : "none" },
            ...(run.strike ? { strike: "sngStrike" } : {}),
            ...(run.href === undefined ? {} : { hyperlink: { url: run.href } }),
            ...(chunkIndex > 0 && pieceIndex === 0 ? { softBreakBefore: true } : {}),
          },
        });
      });
    });
    const first = objects[start]!.options;
    if (paragraph.list) {
      first.bullet = paragraph.list.ordered
        ? { type: "number", style: "arabicPeriod", numberStartAt: paragraph.list.start, indent: paragraph.indent }
        : { characterCode: paragraph.list.level % 2 === 1 ? "2013" : "2022", indent: paragraph.indent };
      if (paragraph.list.level > 0) first.indentLevel = paragraph.list.level;
    } else {
      first.bullet = false;
    }
    if (index > 0 && (text.paragraphGap ?? 0) > 0) first.paraSpaceBefore = text.paragraphGap;
    if (index < paragraphs.length - 1) objects.at(-1)!.options.breakLine = true;
  });
  return objects;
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
  const padding = resolveEdges(node.style.padding);
  const border = node.style.borderColor ? (node.style.borderWidth ?? 0) : 0;
  const rich = text.paragraphs !== undefined;
  slide.addText(rich ? richTextRuns(node) : text.lockLines ? text.lines.join("\n") : text.text, {
    ...basePosition(node),
    objectName: node.id,
    altText: node.role ? `${node.role}: ${text.text}` : text.text,
    ...(rich
      ? {}
      : {
          fontFace: xmlAttribute(exportFontFamily(text.fontFamily)),
          bold: text.fontWeight >= 600,
          italic: text.italic,
          color: text.color,
          transparency: transparency(node.style.opacity, text.colorOpacity),
        }),
    fontSize: text.fontSize,
    align: text.textAlign,
    valign: text.verticalAlign,
    ...(text.direction === "rtl" ? { rtlMode: true } : {}),
    // PptxGenJS maps text box `margin` as [left, right, bottom, top] (lIns, rIns, bIns, tIns).
    margin: [padding.left + border, padding.right + border, padding.bottom + border, padding.top + border],
    fit: "none",
    wrap: !(intrinsicLine || singleLine),
    isTextBox: true,
    lineSpacing: text.fontSize * text.lineHeight,
    charSpacing: text.letterSpacing,
    lang: language,
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
  });
}

function renderShape(slide: PptxSlide, node: LayoutNode, pptx: PptxInstance): void {
  if (!node.shape) return;
  const kind = node.shape.kind;
  const round = kind === "roundRect" || (kind === "rect" && (node.style.borderRadius ?? 0) > 0);
  const w = Math.max(0.01, node.frame.width);
  const h = Math.max(0.01, node.frame.height);
  const [start, end] = shapeArc({ x: 0, y: 0, width: w, height: h }, node.shape.strokeWidth);
  const type = kind === "arc" ? "custGeom" : shapeType(pptx, round ? "roundRect" : kind);
  slide.addShape(type, {
    ...(round ? { rectRadius: cornerRadius(node, 14) } : {}),
    ...(kind === "arc"
      ? {
          points: [
            { moveTo: true, x: toInches(start.x), y: toInches(start.y) },
            {
              x: toInches(end.x),
              y: toInches(end.y),
              curve: {
                type: "cubic",
                x1: toInches(end.c1x),
                y1: toInches(end.c1y),
                x2: toInches(end.c2x),
                y2: toInches(end.c2y),
              },
            },
          ],
        }
      : {}),
    ...basePosition(node),
    objectName: node.id,
    fill: node.shape.fill
      ? { color: node.shape.fill, transparency: transparency(node.style.opacity, node.style.backgroundOpacity) }
      : { color: "FFFFFF", transparency: 100 },
    line:
      node.shape.stroke && node.shape.strokeWidth > 0
        ? {
            color: node.shape.stroke,
            width: node.shape.strokeWidth,
            transparency: transparency(node.style.opacity, node.style.borderOpacity),
          }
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
      ...lineEnds(node.line.beginArrow, node.line.endArrow),
      transparency: transparency(node.style.opacity),
    },
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
  });
}

function labelColor(deck: LayoutDeck, value: string): string {
  return resolveStringToken(deck.theme, value, value).replace(/^#/, "").toUpperCase();
}

const ARROW_SIZE = { sm: "sm", md: "med", lg: "lg" } as const;
const ALLOWED_ARROW_TYPES = new Set<Exclude<ConnectorArrow, "none">>([
  "triangle",
  "stealth",
  "arrow",
  "diamond",
  "oval",
]);

function safeArrowType(kind: ConnectorArrow): Exclude<ConnectorArrow, "none"> | undefined {
  if (kind === "none") return undefined;
  return ALLOWED_ARROW_TYPES.has(kind) ? kind : undefined;
}

function lineEnds(begin: ConnectorArrow, end: ConnectorArrow) {
  const beginArrowType = safeArrowType(begin);
  const endArrowType = safeArrowType(end);
  return {
    ...(beginArrowType === undefined ? {} : { beginArrowType }),
    ...(endArrowType === undefined ? {} : { endArrowType }),
  };
}

export function nativeArrowDimensions(kind: ConnectorArrow, size: ConnectorArrowSize) {
  const steps = arrowHeadSteps(kind, size);
  return { width: ARROW_SIZE[steps.width], length: ARROW_SIZE[steps.length] };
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
    ...lineEnds(connector.beginArrow, connector.endArrow),
    transparency: transparency(node.style.opacity),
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
        lang: xmlAttribute(deck.metadata.language),
      });
    }
  }
}

async function renderImage(
  slide: PptxSlide,
  node: LayoutNode,
  deck: LayoutDeck,
  prepareImage: ImageResolver,
  convertedAssets: ConvertedAsset[],
): Promise<void> {
  if (!node.image) return;
  const prepared = await prepareImage(node.image.src, node.image.exportAs, deck.compatibility);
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
    altText: node.image.decorative ? "" : node.image.alt || " ",
    ...(pptxShadow(node.style.shadow) === undefined ? {} : { shadow: pptxShadow(node.style.shadow) }),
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
  prepareImage: ImageResolver,
  convertedAssets: ConvertedAsset[],
  marker: string,
): Promise<void> {
  const opacity = Number.isFinite(node.style.opacity) ? Math.max(0, Math.min(1, node.style.opacity!)) : 1;
  const rotate = Number.isFinite(node.style.rotate) ? node.style.rotate! : 0;
  const composite =
    node.children.length > 0 || node.type === "table" || node.type === "chart" || node.type === "connector";
  const grouped = composite && (opacity !== 1 || rotate !== 0);
  if (grouped) {
    const { x, y, width, height } = node.frame;
    slide.addShape("rect", {
      objectName: `${marker}start:${opacity}:${rotate}:${x}:${y}:${width}:${height}:${node.id}`,
      ...basePosition(node),
    });
    node = { ...node, style: { ...node.style, opacity: 1, rotate: 0 } };
  }
  if (node.type !== "shape")
    renderBackground(
      slide,
      node.type === "image"
        ? { ...node, style: Object.fromEntries(Object.entries(node.style).filter(([key]) => key !== "shadow")) }
        : node,
      pptx,
    );
  if (node.type === "text") renderText(slide, node, xmlAttribute(deck.metadata.language));
  else if (node.type === "shape") renderShape(slide, node, pptx);
  else if (node.type === "line") renderLine(slide, node, pptx);
  else if (node.type === "image") await renderImage(slide, node, deck, prepareImage, convertedAssets);
  else if (node.type === "table") renderTable(slide, node, deck);
  else if (node.type === "chart") renderChart(slide, node, pptx, deck);
  else if (node.type === "connector") renderConnector(slide, node, deck, pptx);
  // Child frames are slide-relative, including inside native opacity groups.
  for (const child of node.children) await renderNode(slide, child, pptx, deck, prepareImage, convertedAssets, marker);
  if (grouped) slide.addShape("rect", { objectName: marker + "end", x: 0, y: 0, w: 1, h: 1 });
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
  if (rowCount === 0 || columnCount === 0) throw new Error(`Table "${node.id}" must have at least one cell.`);
  slide.addTable([...headerRow, ...body], {
    ...basePosition(node),
    objectName: node.id,
    align: "left",
    valign: "middle",
    margin: [4, 12, 4, 12],
    fontFace: xmlAttribute(exportFontFamily(deck.theme.fonts.sans)),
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
  const ink = chart.ink ?? deck.theme.colors.foreground;
  const chartInk = {
    titleColor: ink,
    legendColor: ink,
    catAxisLabelColor: ink,
    valAxisLabelColor: ink,
    valGridLine: { color: chart.gridColor ?? deck.theme.colors.border, size: 0.75 },
  };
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
        ...chartInk,
        showTitle: Boolean(chart.title),
        ...(chart.title === undefined ? {} : { title: chart.title }),
        altText: chart.alt?.trim() || chartSummary(chart),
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
    ...chartInk,
    showTitle: Boolean(chart.title),
    ...(chart.title === undefined ? {} : { title: chart.title }),
    altText: chart.alt?.trim() || chartSummary(chart),
    showLegend: chart.showLegend ?? true,
    legendPos: chart.legendPos ?? "b",
    // pptxgenjs emits <c:grouping val="stacked"/> + overlap 100 for bar AND area
    // when barGrouping is "stacked"; clustered remains the default otherwise.
    ...((chart.kind === "bar" || chart.kind === "area") && chart.stacked ? { barGrouping: "stacked" } : {}),
    // Quiet chrome that matches the HTML preview: soft axis text, hairline gridlines,
    // no axis lines, and clustered bars with a small gap between series.
    ...(chart.kind === "bar"
      ? { barGapWidthPct: chart.stacked ? 80 : 90, ...(chart.stacked ? {} : { barOverlapPct: -6 }) }
      : {}),
    ...(chart.kind === "pie" || chart.kind === "doughnut"
      ? {}
      : {
          catAxisLabelFontSize: 11,
          catAxisLineShow: false,
          valAxisLabelFontSize: 10,
          valAxisLineShow: false,
        }),
    legendFontSize: 11,
    // PptxGenJS picks a random existing color when it runs out of slice colors.
    // Slices are categories, so they take the theme chart palette in order (the HTML preview matches).
    chartColors:
      chart.kind === "pie" || chart.kind === "doughnut"
        ? chart.categories.map((_, index) => themePalette[index % themePalette.length]!)
        : chartColors,
  });
}

/** Ids of every Line and Connector, whose strokes get round caps and joins. */
export function strokedLineIds(deck: LayoutDeck): Set<string> {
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

const HIDDEN_TITLE_HEIGHT = 36;

/** Object name of the off-slide accessible title added for `<Slide title>` without a visible title. */
export function hiddenTitleId(slideId: string): string {
  return `${slideId}--accessible-title`;
}

export const PPTX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

export async function drawPresentation(deck: LayoutDeck, prepareImage: ImageResolver) {
  const pptx = new PptxConstructor();
  const layoutName = "PPTX_UI_CUSTOM";
  pptx.defineLayout({ name: layoutName, width: toInches(deck.size.width), height: toInches(deck.size.height) });
  pptx.layout = layoutName;
  pptx.author = deck.metadata.author ?? "PPTX UI";
  pptx.company = deck.metadata.company ?? "";
  pptx.subject = deck.metadata.subject ?? "";
  pptx.title = deck.metadata.title ?? "Untitled presentation";
  pptx.lang = xmlAttribute(deck.metadata.language);
  pptx.theme = {
    headFontFace: xmlAttribute(exportFontFamily(deck.theme.fonts.display)),
    bodyFontFace: xmlAttribute(exportFontFamily(deck.theme.fonts.sans)),
  };

  const convertedAssets: ConvertedAsset[] = [];
  const marker = Array.from(crypto.getRandomValues(new Uint32Array(4)), (word) =>
    word.toString(16).padStart(8, "0"),
  ).join("");

  const hasSections = deck.slides.some((slide) => slide.section !== undefined);
  let previousSectionTitle: string | undefined;
  let sectionTitle: string | undefined;
  let sectionIndex = 0;
  for (const layoutSlide of deck.slides) {
    const section = layoutSlide.section || "Default";
    if (hasSections && section !== previousSectionTitle) {
      sectionTitle = `${marker}section:${++sectionIndex}:${section}`;
      previousSectionTitle = section;
      pptx.addSection({ title: sectionTitle });
    }
    const slide = pptx.addSlide(sectionTitle ? { sectionTitle } : undefined);
    slide.background = { color: layoutSlide.background };
    if (layoutSlide.hidden) slide.hidden = true;
    if (layoutSlide.notes) slide.addNotes(layoutSlide.notes);
    for (const node of layoutSlide.nodes)
      await renderNode(slide, node, pptx, deck, prepareImage, convertedAssets, marker);
    // A slide named only by <Slide title> gets the title Microsoft recommends
    // for screen readers: a title placeholder positioned above the slide.
    const accessibility = slideAccessibility(layoutSlide);
    if (accessibility.titleSource === "hidden" && accessibility.title) {
      slide.addText(accessibility.title, {
        objectName: hiddenTitleId(layoutSlide.id),
        x: 0,
        y: toInches(-HIDDEN_TITLE_HEIGHT - 12),
        w: toInches(deck.size.width),
        h: toInches(HIDDEN_TITLE_HEIGHT),
        fontSize: 18,
        fontFace: xmlAttribute(exportFontFamily(deck.theme.fonts.display)),
        color: "000000",
        lang: xmlAttribute(deck.metadata.language),
      });
    }
  }

  const bytes = await pptx.write({ outputType: "uint8array", compression: false });
  return { bytes, convertedAssets, marker };
}
