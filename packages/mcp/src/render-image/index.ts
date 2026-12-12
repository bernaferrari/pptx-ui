import { readImageFile } from "@pptx-ui/core/image-files";
import { createRequire } from "node:module";
import { resolve } from "node:path";
import {
  connectorDashArray,
  shapeArc,
  shapePolygon,
  revealFrames,
  resolveEdges,
  connectorHead,
  connectorHeadTrim,
  resolveStringToken,
  trimConnectorPath,
  tableColumnWidths,
  type ConnectorArrow,
  type ConnectorArrowSize,
  type ConnectorPathCommand,
  type LayoutDeck,
  type LayoutNode,
  type LayoutSlide,
} from "@pptx-ui/core";
import { renderChartSvg, themeChartPalette } from "pptx-ui/render-html";
import type { CanvasRenderingContext2D as SkiaContext, Image as SkiaImage } from "skia-canvas";

const require = createRequire(import.meta.url);

export interface RenderSlideImageOptions {
  /** Device pixels per point. Defaults to 1.5 (a 960×540 deck becomes 1440×810). */
  readonly scale?: number;
  /** Directory that relative image paths resolve against. Defaults to `process.cwd()`. */
  readonly cwd?: string;
  /**
   * Draw dashed outlines and red borders on overflowing text, matching the
   * HTML preview's frame overlay.
   */
  readonly showFrames?: boolean;
}

export interface SlideImage {
  readonly slideId: string;
  readonly mediaType: "image/png";
  readonly width: number;
  readonly height: number;
  readonly bytes: Uint8Array;
  /** Nodes that the raster preview could only approximate, keyed by reason. */
  readonly approximations: readonly { readonly nodeId: string; readonly reason: string }[];
}

const MAX_PIXELS = 4096 * 4096;

function hex(value: string | undefined, fallback = "000000"): string {
  const stripped = (value ?? "").trim().replace(/^#/u, "").toUpperCase();
  if (/^[0-9A-F]{6}$/u.test(stripped)) return `#${stripped}`;
  if (/^[0-9A-F]{3}$/u.test(stripped))
    return `#${stripped
      .split("")
      .map((part) => part + part)
      .join("")}`;
  return `#${fallback}`;
}

function rgba(color: string, opacity: number): string {
  const value = hex(color).slice(1);
  const r = Number.parseInt(value.slice(0, 2), 16);
  const g = Number.parseInt(value.slice(2, 4), 16);
  const b = Number.parseInt(value.slice(4, 6), 16);
  return `rgba(${r},${g},${b},${Math.max(0, Math.min(1, opacity))})`;
}

function roundedRect(ctx: SkiaContext, x: number, y: number, width: number, height: number, radius: number): void {
  const r = Math.max(0, Math.min(radius, width / 2, height / 2));
  ctx.beginPath();
  if (r === 0) {
    ctx.rect(x, y, width, height);
    return;
  }
  ctx.moveTo(x + r, y);
  ctx.arcTo(x + width, y, x + width, y + height, r);
  ctx.arcTo(x + width, y + height, x, y + height, r);
  ctx.arcTo(x, y + height, x, y, r);
  ctx.arcTo(x, y, x + width, y, r);
  ctx.closePath();
}

function font(weight: number, size: number, family: string, italic = false): string {
  const safeFamily = family.replace(/["\\]/gu, "");
  return `${italic ? "italic " : ""}${Math.round(weight)} ${Math.max(1, size)}px "${safeFamily}", Arial, sans-serif`;
}

function wrapCanvasText(ctx: SkiaContext, text: string, maxWidth: number): string[] {
  const paragraphs = text.split(/\r\n?|\n/u);
  if (maxWidth <= 0) return paragraphs;
  const wrapped: string[] = [];
  for (const paragraph of paragraphs) {
    if (!paragraph || ctx.measureText(paragraph).width <= maxWidth) {
      wrapped.push(paragraph);
      continue;
    }
    const words = paragraph.split(/(\s+)/u).filter(Boolean);
    let current = "";
    for (const part of words) {
      const candidate = current ? `${current}${part}` : part.trimStart();
      if (!current || ctx.measureText(candidate).width <= maxWidth) {
        current = candidate;
      } else {
        wrapped.push(current.trimEnd());
        current = part.trimStart();
      }
    }
    if (current || wrapped.length === 0) wrapped.push(current.trimEnd());
  }
  return wrapped;
}

class Painter {
  readonly approximations: { nodeId: string; reason: string }[] = [];
  readonly #images = new Map<string, Promise<SkiaImage | undefined>>();

  constructor(
    private readonly ctx: SkiaContext,
    private readonly deck: LayoutDeck,
    private readonly slide: LayoutSlide,
    private readonly cwd: string,
    private readonly showFrames: boolean,
  ) {}

  async paintNodes(nodes: readonly LayoutNode[]): Promise<void> {
    const ordered = nodes
      .map((node, index) => ({ node, index }))
      .sort((a, b) => (a.node.style.zIndex ?? 0) - (b.node.style.zIndex ?? 0) || a.index - b.index);
    for (const { node } of ordered) await this.paint(node);
  }

  async paint(node: LayoutNode): Promise<void> {
    const { ctx } = this;
    const { frame, style } = node;
    ctx.save();
    ctx.globalAlpha *= style.opacity ?? 1;
    if (style.rotate) {
      const cx = frame.x + frame.width / 2;
      const cy = frame.y + frame.height / 2;
      ctx.translate(cx, cy);
      ctx.rotate((style.rotate * Math.PI) / 180);
      ctx.translate(-cx, -cy);
    }
    if (node.type !== "line" && node.type !== "connector" && node.type !== "shape") this.surface(node);

    switch (node.type) {
      case "text":
        this.text(node);
        break;
      case "shape":
        this.shape(node);
        break;
      case "line":
        this.line(node);
        break;
      case "connector":
        this.connector(node);
        break;
      case "image":
        await this.image(node);
        break;
      case "table":
        this.table(node);
        break;
      case "chart":
        await this.chart(node);
        break;
      default:
        break;
    }
    if (this.showFrames) {
      ctx.save();
      ctx.setLineDash([3, 3]);
      ctx.lineWidth = 0.75;
      ctx.strokeStyle = "rgba(255,43,106,0.55)";
      ctx.strokeRect(frame.x, frame.y, frame.width, frame.height);
      ctx.restore();
    }
    if (node.text?.overflowed) {
      ctx.save();
      ctx.lineWidth = 3;
      ctx.strokeStyle = "#FF334F";
      ctx.strokeRect(frame.x, frame.y, frame.width, frame.height);
      ctx.restore();
    }
    if (node.type !== "connector") await this.paintNodes(node.children);
    ctx.restore();
  }

  surface(node: LayoutNode): void {
    const { ctx } = this;
    const { frame, style } = node;
    const radius = style.borderRadius ?? 0;
    const hasFill = Boolean(style.backgroundColor);
    const hasBorder = Boolean(style.borderColor) && (style.borderWidth ?? 0) > 0;
    if (!hasFill && !hasBorder) return;
    ctx.save();
    if (style.shadow && hasFill) {
      const angle = (style.shadow.angle * Math.PI) / 180;
      ctx.shadowColor = rgba(style.shadow.color, style.shadow.opacity);
      ctx.shadowBlur = style.shadow.blur;
      ctx.shadowOffsetX = Math.cos(angle) * style.shadow.distance;
      ctx.shadowOffsetY = Math.sin(angle) * style.shadow.distance;
    }
    roundedRect(ctx, frame.x, frame.y, frame.width, frame.height, radius);
    if (hasFill) {
      ctx.fillStyle = hex(style.backgroundColor);
      ctx.fill();
    }
    ctx.restore();
    if (hasBorder) {
      const width = style.borderWidth ?? 0;
      ctx.save();
      roundedRect(
        ctx,
        frame.x + width / 2,
        frame.y + width / 2,
        frame.width - width,
        frame.height - width,
        Math.max(0, radius - width / 2),
      );
      ctx.lineWidth = width;
      ctx.strokeStyle = hex(style.borderColor);
      ctx.stroke();
      ctx.restore();
    }
  }

  text(node: LayoutNode): void {
    const text = node.text;
    if (!text) return;
    const { ctx } = this;
    const padding = resolveEdges(node.style.padding);
    const border = node.style.borderColor ? (node.style.borderWidth ?? 0) : 0;
    const frame = {
      x: node.frame.x + padding.left + border,
      y: node.frame.y + padding.top + border,
      width: Math.max(0, node.frame.width - padding.left - padding.right - 2 * border),
      height: Math.max(0, node.frame.height - padding.top - padding.bottom - 2 * border),
    };
    ctx.save();
    ctx.beginPath();
    ctx.rect(frame.x, frame.y, frame.width, frame.height);
    ctx.clip();
    ctx.font = font(text.fontWeight, text.fontSize, text.fontFamilyUsed ?? text.fontFamily, text.italic);
    if ("letterSpacing" in ctx) (ctx as unknown as { letterSpacing: string }).letterSpacing = `${text.letterSpacing}px`;
    ctx.fillStyle = hex(text.color);
    ctx.textBaseline = "middle";
    ctx.direction = text.direction ?? "ltr";
    ctx.textAlign = text.textAlign === "center" ? "center" : text.textAlign === "right" ? "right" : "left";
    const lineHeight = text.fontSize * text.lineHeight;
    const blockHeight = lineHeight * text.lines.length;
    const top =
      text.verticalAlign === "middle"
        ? frame.y + (frame.height - blockHeight) / 2
        : text.verticalAlign === "bottom"
          ? frame.y + frame.height - blockHeight
          : frame.y;
    const x =
      ctx.textAlign === "center"
        ? frame.x + frame.width / 2
        : ctx.textAlign === "right"
          ? frame.x + frame.width
          : frame.x;
    text.lines.forEach((line, index) => ctx.fillText(line, x, top + lineHeight * (index + 0.5)));
    ctx.restore();
  }

  shape(node: LayoutNode): void {
    const shape = node.shape;
    if (!shape) return;
    const { ctx } = this;
    const { x, y, width, height } = node.frame;
    const polygon = shapePolygon(shape.kind, width, height);
    if (polygon) {
      ctx.beginPath();
      polygon.forEach((point, index) => {
        if (index === 0) ctx.moveTo(x + point.x, y + point.y);
        else ctx.lineTo(x + point.x, y + point.y);
      });
      ctx.closePath();
    } else if (shape.kind === "ellipse") {
      ctx.beginPath();
      ctx.ellipse(x + width / 2, y + height / 2, Math.max(0, width / 2), Math.max(0, height / 2), 0, 0, Math.PI * 2);
    } else if (shape.kind === "arc") {
      const [start, end] = shapeArc(node.frame, shape.strokeWidth);
      ctx.beginPath();
      ctx.moveTo(start.x, start.y);
      ctx.bezierCurveTo(end.c1x, end.c1y, end.c2x, end.c2y, end.x, end.y);
    } else {
      roundedRect(ctx, x, y, width, height, node.style.borderRadius ?? (shape.kind === "roundRect" ? 14 : 0));
    }
    const shadow = node.style.shadow;
    const applyShadow = () => {
      if (!shadow) return;
      const angle = (shadow.angle * Math.PI) / 180;
      ctx.shadowColor = rgba(shadow.color, shadow.opacity);
      ctx.shadowBlur = shadow.blur;
      ctx.shadowOffsetX = Math.cos(angle) * shadow.distance;
      ctx.shadowOffsetY = Math.sin(angle) * shadow.distance;
    };
    const clearShadow = () => {
      ctx.shadowColor = "transparent";
      ctx.shadowBlur = 0;
      ctx.shadowOffsetX = 0;
      ctx.shadowOffsetY = 0;
    };
    if (shape.fill) {
      applyShadow();
      ctx.fillStyle = hex(shape.fill);
      ctx.fill();
      clearShadow();
    }
    if (shape.stroke && shape.strokeWidth > 0) {
      if (!shape.fill) applyShadow();
      ctx.lineWidth = shape.strokeWidth;
      ctx.strokeStyle = hex(shape.stroke);
      ctx.stroke();
      if (!shape.fill) clearShadow();
    }
  }

  arrowHeads(
    path: readonly ConnectorPathCommand[],
    begin: ConnectorArrow,
    end: ConnectorArrow,
    arrowSize: ConnectorArrowSize,
    lineWidth: number,
    color: string,
  ): void {
    const { ctx } = this;
    for (const [kind, which] of [
      [begin, "begin"],
      [end, "end"],
    ] as const) {
      const head = connectorHead(kind, path, which, arrowSize, lineWidth);
      if (!head) continue;
      ctx.save();
      ctx.fillStyle = color;
      ctx.strokeStyle = color;
      ctx.lineWidth = head.strokeWidth;
      ctx.lineJoin = "round";
      ctx.lineCap = "round";
      ctx.setLineDash([]);
      ctx.beginPath();
      if (head.circle) ctx.arc(head.circle.cx, head.circle.cy, head.circle.r, 0, Math.PI * 2);
      else
        head.points.forEach((point, index) =>
          index === 0 ? ctx.moveTo(point.x, point.y) : ctx.lineTo(point.x, point.y),
        );
      if (head.closed) {
        ctx.closePath();
        ctx.fill();
      }
      ctx.stroke();
      ctx.restore();
    }
  }

  strokePath(path: readonly ConnectorPathCommand[], color: string, width: number, dash: string | undefined): void {
    const { ctx } = this;
    ctx.save();
    ctx.strokeStyle = color;
    ctx.lineWidth = width;
    ctx.lineJoin = "round";
    ctx.lineCap = "round";
    ctx.setLineDash(connectorDashArray(dash as "solid" | "dash" | "dot" | undefined, width));
    ctx.beginPath();
    for (const command of path) {
      if (command.op === "move") ctx.moveTo(command.x, command.y);
      else if (command.op === "line") ctx.lineTo(command.x, command.y);
      else if (command.op === "quad") ctx.quadraticCurveTo(command.cx, command.cy, command.x, command.y);
      else ctx.bezierCurveTo(command.c1x, command.c1y, command.c2x, command.c2y, command.x, command.y);
    }
    ctx.stroke();
    ctx.restore();
  }

  stroke(points: readonly { x: number; y: number }[], color: string, width: number, dash: string | undefined): void {
    const { ctx } = this;
    ctx.save();
    ctx.strokeStyle = color;
    ctx.lineWidth = width;
    ctx.setLineDash(dash === "dash" ? [8, 5] : dash === "dot" ? [2, 4] : []);
    ctx.beginPath();
    points.forEach((point, index) => (index === 0 ? ctx.moveTo(point.x, point.y) : ctx.lineTo(point.x, point.y)));
    ctx.stroke();
    ctx.restore();
  }

  line(node: LayoutNode): void {
    const line = node.line;
    if (!line) return;
    const { x, y, width, height } = node.frame;
    const start = { x, y };
    const end = { x: x + width, y: y + height };
    const color = hex(resolveStringToken(this.deck.theme, line.color, this.deck.theme.colors.foreground));
    const path = [
      { op: "move" as const, ...start },
      { op: "line" as const, ...end },
    ];
    this.strokePath(
      trimConnectorPath(
        path,
        connectorHeadTrim(line.beginArrow, line.arrowSize, line.width),
        connectorHeadTrim(line.endArrow, line.arrowSize, line.width),
      ),
      color,
      line.width,
      line.dash,
    );
    this.arrowHeads(path, line.beginArrow, line.endArrow, line.arrowSize, line.width, color);
  }

  connector(node: LayoutNode): void {
    const connector = node.connector;
    if (
      !connector ||
      connector.unresolved ||
      connector.x1 === undefined ||
      connector.y1 === undefined ||
      connector.x2 === undefined ||
      connector.y2 === undefined
    ) {
      this.approximations.push({ nodeId: node.id, reason: "unresolved-connector" });
      return;
    }
    const path = connector.path ?? [
      { op: "move" as const, x: connector.x1, y: connector.y1 },
      { op: "line" as const, x: connector.x2, y: connector.y2 },
    ];
    const color = hex(
      resolveStringToken(this.deck.theme, connector.color, this.deck.theme.colors.mutedForeground),
      "334155",
    );
    const width = connector.width;
    const trimmed = trimConnectorPath(
      path,
      connectorHeadTrim(connector.beginArrow, connector.arrowSize, width),
      connectorHeadTrim(connector.endArrow, connector.arrowSize, width),
    );
    this.strokePath(trimmed, color, width, connector.dash);
    this.arrowHeads(path, connector.beginArrow, connector.endArrow, connector.arrowSize, width, color);
    const points = [
      { x: connector.x1, y: connector.y1 },
      { x: connector.x2, y: connector.y2 },
    ];
    if (connector.label) {
      const first = points[0]!;
      const last = points[points.length - 1]!;
      const mx = connector.labelPoint?.x ?? (first.x + last.x) / 2;
      const my = connector.labelPoint?.y ?? (first.y + last.y) / 2;
      const { ctx } = this;
      ctx.save();
      ctx.font = font(700, 10, this.deck.theme.fonts.sans);
      const labelWidth = ctx.measureText(connector.label).width + 14;
      const themed = (value: string) => hex(resolveStringToken(this.deck.theme, value, value));
      ctx.fillStyle = themed(this.deck.theme.colors.background);
      roundedRect(ctx, mx - labelWidth / 2, my - 9, labelWidth, 18, 9);
      ctx.fill();
      ctx.strokeStyle = themed(this.deck.theme.colors.border);
      ctx.lineWidth = 0.75;
      ctx.stroke();
      ctx.fillStyle = themed(this.deck.theme.colors.mutedForeground);
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(connector.label, mx, my);
      ctx.restore();
    }
  }

  async loadImage(src: string): Promise<SkiaImage | undefined> {
    const cached = this.#images.get(src);
    if (cached) return cached;
    const pending = (async () => {
      const { loadImage } = require("skia-canvas") as typeof import("skia-canvas");
      async function decodeAvif(bytes: Buffer) {
        const { default: sharp } = await import("sharp");
        return loadImage(await sharp(bytes).png().toBuffer());
      }
      const avif = /^data:image\/avif;base64,/iu.exec(src);
      if (avif) return decodeAvif(Buffer.from(src.slice(avif[0].length), "base64"));
      if (/^data:/iu.test(src)) return loadImage(src);
      if (/^[a-z][a-z0-9+.-]*:/iu.test(src)) return undefined;
      const { bytes, mediaType } = await readImageFile(this.cwd, src);
      return mediaType === "image/avif" ? decodeAvif(bytes) : loadImage(bytes);
    })().catch(() => undefined);
    this.#images.set(src, pending);
    return pending;
  }

  async image(node: LayoutNode): Promise<void> {
    const image = node.image;
    if (!image) return;
    const { ctx } = this;
    const { x, y, width, height } = node.frame;
    const loaded = await this.loadImage(image.src);
    ctx.save();
    roundedRect(ctx, x, y, width, height, node.style.borderRadius ?? 0);
    ctx.clip();
    if (!loaded) {
      this.approximations.push({ nodeId: node.id, reason: "image-unavailable" });
      ctx.fillStyle = "#E5E9EE";
      ctx.fillRect(x, y, width, height);
      ctx.strokeStyle = "#B6C0CA";
      ctx.beginPath();
      ctx.moveTo(x, y);
      ctx.lineTo(x + width, y + height);
      ctx.moveTo(x + width, y);
      ctx.lineTo(x, y + height);
      ctx.stroke();
      ctx.restore();
      return;
    }
    const sourceRatio = loaded.width / Math.max(1, loaded.height);
    const frameRatio = width / Math.max(1, height);
    let drawWidth = width;
    let drawHeight = height;
    if (image.fit === "contain" || image.fit === "cover") {
      const widthLimited = image.fit === "contain" ? sourceRatio > frameRatio : sourceRatio < frameRatio;
      drawWidth = widthLimited ? width : height * sourceRatio;
      drawHeight = widthLimited ? width / sourceRatio : height;
    }
    ctx.drawImage(loaded, x + (width - drawWidth) / 2, y + (height - drawHeight) / 2, drawWidth, drawHeight);
    ctx.restore();
  }

  table(node: LayoutNode): void {
    const table = node.table;
    if (!table) return;
    const { ctx, deck } = this;
    const { x, y, width, height } = node.frame;
    const fontSize = table.fontSize ?? 12;
    const borderColor = hex(table.borderColor ?? deck.theme.colors.border, "D9E0E5");
    const borderWidth = table.borderWidth ?? 0.75;
    const borders = table.borders ?? "rows";
    const headerFill = table.headerFill === undefined ? undefined : hex(table.headerFill, "EEF1F4");
    const stripeFill = hex(deck.theme.colors.muted, "EEF1F4");
    const headerColor = hex(table.headerColor ?? deck.theme.colors.mutedForeground, "626F7C");
    const foreground = hex(deck.theme.colors.foreground, "152536");
    const family = deck.theme.fonts.sans;
    const columnCount = Math.max(table.columns.length, ...table.rows.map((row) => row.length), 1);
    const widths = tableColumnWidths(table.columns, columnCount, width);
    const flexWidth = columnCount > 0 ? width / columnCount : width;
    const showHeader = table.header && table.columns.some((column) => column.header);
    const rows: {
      cells: { text: string; align?: string | undefined; bold?: boolean; fill?: string; color?: string }[];
      header: boolean;
    }[] = [
      ...(showHeader
        ? [
            {
              header: true,
              cells: table.columns.map((column) => ({
                text: column.header ?? "",
                ...(column.align ? { align: column.align } : {}),
                bold: true,
              })),
            },
          ]
        : []),
      ...table.rows.map((row) => ({
        header: false,
        cells: row.map((cell, index) => ({
          text: cell.text,
          ...((cell.align ?? table.columns[index]?.align) ? { align: cell.align ?? table.columns[index]?.align } : {}),
          ...(cell.bold ? { bold: true } : {}),
          ...(cell.fill ? { fill: String(cell.fill) } : {}),
          ...(cell.color ? { color: String(cell.color) } : {}),
        })),
      })),
    ];
    const rowHeight = height / Math.max(1, rows.length);
    ctx.save();
    ctx.beginPath();
    ctx.rect(x, y, width, height);
    ctx.clip();
    ctx.textBaseline = "middle";
    rows.forEach((row, rowIndex) => {
      let cellX = x;
      const cellY = y + rowIndex * rowHeight;
      row.cells.forEach((cell, columnIndex) => {
        const cellWidth = widths[columnIndex] ?? flexWidth;
        const fill = row.header
          ? headerFill
          : cell.fill
            ? hex(cell.fill)
            : table.striped && (rowIndex - (showHeader ? 1 : 0)) % 2 === 1
              ? stripeFill
              : undefined;
        if (fill) {
          ctx.fillStyle = fill;
          ctx.fillRect(cellX, cellY, cellWidth, rowHeight);
        }
        ctx.save();
        ctx.beginPath();
        ctx.rect(cellX + 12, cellY, Math.max(0, cellWidth - 24), rowHeight);
        ctx.clip();
        ctx.font = font(cell.bold ? 700 : 400, fontSize, family);
        ctx.fillStyle = row.header ? headerColor : cell.color ? hex(cell.color) : foreground;
        ctx.textAlign = cell.align === "center" ? "center" : cell.align === "right" ? "right" : "left";
        const textX =
          ctx.textAlign === "center"
            ? cellX + cellWidth / 2
            : ctx.textAlign === "right"
              ? cellX + cellWidth - 12
              : cellX + 12;
        const maxTextWidth = Math.max(0, cellWidth - 24);
        const lines = wrapCanvasText(ctx, cell.text, maxTextWidth);
        const lineHeight = fontSize * 1.2;
        const top = cellY + (rowHeight - lineHeight * lines.length) / 2;
        lines.forEach((line, index) => ctx.fillText(line, textX, top + (index + 0.5) * lineHeight));
        ctx.restore();
        cellX += cellWidth;
      });
      const lastRow = rowIndex === rows.length - 1;
      if (borders === "none" || (borders === "rows" && lastRow)) return;
      ctx.strokeStyle = borderColor;
      ctx.lineWidth = row.header && headerFill === undefined ? Math.max(1.25, borderWidth * 2) : borderWidth;
      ctx.beginPath();
      ctx.moveTo(x, cellY + rowHeight);
      ctx.lineTo(x + width, cellY + rowHeight);
      ctx.stroke();
    });
    if (borders === "grid") {
      ctx.strokeStyle = borderColor;
      ctx.lineWidth = borderWidth;
      let columnX = x;
      for (const columnWidth of widths.slice(0, -1)) {
        columnX += columnWidth;
        ctx.beginPath();
        ctx.moveTo(columnX, y);
        ctx.lineTo(columnX, y + height);
        ctx.stroke();
      }
      ctx.strokeRect(x, y, width, height);
    }
    ctx.restore();
  }

  async chart(node: LayoutNode): Promise<void> {
    const svg = renderChartSvg(
      node,
      themeChartPalette(this.deck),
      node.chart?.ink ?? this.deck.theme.colors.foreground,
    );
    if (!svg) return;
    const { loadImage } = require("skia-canvas") as typeof import("skia-canvas");
    try {
      const image = await loadImage(Buffer.from(svg));
      this.ctx.drawImage(image, node.frame.x, node.frame.y, node.frame.width, node.frame.height);
    } catch {
      this.approximations.push({ nodeId: node.id, reason: "chart-unrendered" });
    }
  }
}

/** Paint one compiled slide to PNG. The deck must come from `compile()`; no layout runs here. */
export async function renderSlideImage(
  deck: LayoutDeck,
  slideId: string,
  options: RenderSlideImageOptions = {},
): Promise<SlideImage> {
  deck = revealFrames(deck);
  const slide = deck.slides.find((candidate) => candidate.id === slideId);
  if (!slide)
    throw new Error(`Slide not found: ${slideId}. Available slides: ${deck.slides.map((item) => item.id).join(", ")}`);
  const requestedScale = options.scale ?? 1.5;
  if (!Number.isFinite(requestedScale) || requestedScale <= 0) throw new Error("scale must be a positive number.");
  const maxScale = Math.sqrt(MAX_PIXELS / Math.max(1, slide.size.width * slide.size.height));
  const scale = Math.min(requestedScale, maxScale);
  const width = Math.max(1, Math.round(slide.size.width * scale));
  const height = Math.max(1, Math.round(slide.size.height * scale));
  const { Canvas } = require("skia-canvas") as typeof import("skia-canvas");
  const canvas = new Canvas(width, height);
  // CPU raster keeps output deterministic and avoids GPU shader warm-up in headless servers.
  (canvas as unknown as { gpu: boolean }).gpu = false;
  const ctx = canvas.getContext("2d");
  ctx.scale(scale, scale);
  ctx.fillStyle = hex(slide.background, "F7F8FA");
  ctx.fillRect(0, 0, slide.size.width, slide.size.height);
  const painter = new Painter(ctx, deck, slide, resolve(options.cwd ?? process.cwd()), options.showFrames ?? false);
  await painter.paintNodes(slide.nodes);
  const bytes = new Uint8Array(await canvas.toBuffer("png"));
  return Object.freeze({
    slideId,
    mediaType: "image/png" as const,
    width,
    height,
    bytes,
    approximations: Object.freeze([...painter.approximations]),
  });
}

export interface ContactSheet {
  readonly page: number;
  readonly pages: number;
  readonly width: number;
  readonly height: number;
  readonly total: number;
  readonly slides: readonly { id: string; number: number; approximations: SlideImage["approximations"] }[];
  readonly bytes: Uint8Array;
}

/** Bounded contact sheet of visible slides, with one-based page numbers. */
export async function renderContactSheet(
  deck: LayoutDeck,
  options: { cwd?: string; page?: number; showFrames?: boolean } = {},
): Promise<ContactSheet> {
  deck = revealFrames(deck);
  const visible = deck.slides.filter((s) => !s.hidden);
  if (!visible.length) throw new Error("There are no visible slides to preview.");
  const page = options.page ?? 1;
  const pages = Math.ceil(visible.length / 12);
  if (!Number.isInteger(page) || page < 1 || page > pages)
    throw new Error(`Choose a contact sheet page from 1 to ${pages}.`);
  const offset = (page - 1) * 12;
  const batch = visible.slice(offset, offset + 12);
  const columns = batch.length < 3 ? batch.length : batch.length === 4 ? 2 : 3;
  const tileWidth = 448,
    tileHeight = 280,
    gap = 24,
    caption = 32;
  const width = gap + columns * (tileWidth + gap);
  const height = gap + Math.ceil(batch.length / columns) * (tileHeight + caption + gap);
  const { Canvas } = require("skia-canvas") as typeof import("skia-canvas");
  const canvas = new Canvas(width, height);
  (canvas as unknown as { gpu: boolean }).gpu = false;
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#E9EDF2";
  ctx.fillRect(0, 0, width, height);
  const slides = [];
  for (const [index, slide] of batch.entries()) {
    const scale = Math.min(tileWidth / slide.size.width, tileHeight / slide.size.height);
    const x = gap + (index % columns) * (tileWidth + gap);
    const y = gap + Math.floor(index / columns) * (tileHeight + caption + gap);
    const number = offset + index + 1;
    ctx.save();
    ctx.translate(x + (tileWidth - slide.size.width * scale) / 2, y + (tileHeight - slide.size.height * scale) / 2);
    ctx.scale(scale, scale);
    ctx.beginPath();
    ctx.rect(0, 0, slide.size.width, slide.size.height);
    ctx.clip();
    ctx.fillStyle = hex(slide.background, "F7F8FA");
    ctx.fillRect(0, 0, slide.size.width, slide.size.height);
    const painter = new Painter(ctx, deck, slide, resolve(options.cwd ?? process.cwd()), options.showFrames ?? false);
    await painter.paintNodes(slide.nodes);
    ctx.restore();
    ctx.fillStyle = "#263247";
    ctx.font = "bold 15px sans-serif";
    ctx.fillText(`${String(number).padStart(2, "0")}    ${slide.id}`, x, y + tileHeight + 20, tileWidth);
    slides.push({ number, id: slide.id, approximations: painter.approximations });
  }
  return {
    width,
    height,
    page,
    pages,
    total: visible.length,
    slides,
    bytes: new Uint8Array(await canvas.toBuffer("png")),
  };
}
