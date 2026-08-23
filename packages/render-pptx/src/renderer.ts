import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import PptxGenJSImport from "pptxgenjs";
import {
  toInches,
  type DeckSpec,
  type LayoutDeck,
  type LayoutNode,
  type RenderArtifact,
  type Shadow,
} from "@pptx-ui/core";
import { prepareImage } from "./assets.js";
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
  writeFile(options: { fileName: string; compression?: boolean }): Promise<string>;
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
  slide.addShape(style.borderRadius && style.borderRadius > 0 ? (pptx.ShapeType.roundRect ?? "roundRect") : (pptx.ShapeType.rect ?? "rect"), {
    ...position,
    objectName: `${node.id}__surface`,
    fill: style.backgroundColor
      ? { color: style.backgroundColor, transparency: transparency(style.opacity) }
      : { color: "FFFFFF", transparency: 100 },
    line: style.borderColor && (style.borderWidth ?? 0) > 0
      ? { color: style.borderColor, width: style.borderWidth }
      : { color: "FFFFFF", transparency: 100 },
    ...(pptxShadow(style.shadow) === undefined ? {} : { shadow: pptxShadow(style.shadow) }),
    ...(style.rotate === undefined ? {} : { rotate: style.rotate }),
  });
}

function renderText(slide: PptxSlide, node: LayoutNode, language: string): void {
  if (!node.text) return;
  const text = node.text;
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
    line: node.shape.stroke && node.shape.strokeWidth > 0
      ? { color: node.shape.stroke, width: node.shape.strokeWidth }
      : { color: "FFFFFF", transparency: 100 },
    ...(pptxShadow(node.style.shadow) === undefined ? {} : { shadow: pptxShadow(node.style.shadow) }),
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
  });
}

function renderLine(slide: PptxSlide, node: LayoutNode, pptx: PptxInstance): void {
  if (!node.line) return;
  const dashMap = { solid: "solid", dash: "dash", dot: "dash" } as const;
  const arrowMap = { none: "none", triangle: "triangle", oval: "oval" } as const;
  slide.addShape(pptx.ShapeType.line ?? "line", {
    ...basePosition(node),
    objectName: node.id,
    line: {
      color: node.line.color,
      width: node.line.width,
      dash: dashMap[node.line.dash],
      beginArrowType: arrowMap[node.line.beginArrow],
      endArrowType: arrowMap[node.line.endArrow],
      transparency: transparency(node.style.opacity),
    },
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
  });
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
  const sizingType = node.image.fit === "fill" ? undefined : node.image.fit;
  slide.addImage({
    ...position,
    ...(prepared.path ? { path: prepared.path } : { data: prepared.data ?? "" }),
    objectName: node.id,
    altText: node.image.alt,
    transparency: transparency(node.style.opacity),
    ...(node.style.rotate === undefined ? {} : { rotate: node.style.rotate }),
    ...(sizingType === undefined ? {} : { sizing: { type: sizingType, w: position.w, h: position.h } }),
  });
}

async function renderNode(
  slide: PptxSlide,
  node: LayoutNode,
  pptx: PptxInstance,
  deck: LayoutDeck,
  cwd: string,
  convertedAssets: ConvertedAsset[],
): Promise<void> {
  renderBackground(slide, node, pptx);
  if (node.type === "text") renderText(slide, node, deck.metadata.language);
  else if (node.type === "shape") renderShape(slide, node, pptx);
  else if (node.type === "line") renderLine(slide, node, pptx);
  else if (node.type === "image") await renderImage(slide, node, deck, cwd, convertedAssets);
  else if (node.type === "table") renderTable(slide, node, deck);
  else if (node.type === "chart") renderChart(slide, node, pptx, deck);
  for (const child of node.children) await renderNode(slide, child, pptx, deck, cwd, convertedAssets);
}

function cellText(cell: { text: string }): string {
  return cell.text;
}

function renderTable(slide: PptxSlide, node: LayoutNode, deck: LayoutDeck): void {
  if (!node.table) return;
  const headerFill = node.table.headerFill ?? deck.theme.colors.muted;
  const headerColor = node.table.headerColor ?? deck.theme.colors.mutedForeground;
  const headerRow = node.table.header && node.table.columns.some((column) => column.header)
    ? [node.table.columns.map((column) => ({
      text: column.header ?? "",
      options: {
        bold: true,
        fill: { color: headerFill },
        color: headerColor,
        align: column.align ?? "left",
      },
    }))]
    : [];
  const body = node.table.rows.map((row) => row.map((cell) => ({
    text: cellText(cell),
    options: {
      ...(cell.bold === undefined ? {} : { bold: cell.bold }),
      ...(cell.align === undefined ? {} : { align: cell.align }),
      ...(cell.fill === undefined ? {} : { fill: { color: String(cell.fill).replace(/^#/, "") } }),
      ...(cell.color === undefined ? {} : { color: String(cell.color).replace(/^#/, "") }),
    },
  })));
  const colW = node.table.columns.length > 0 && node.table.columns.every((column) => typeof column.width === "number")
    ? node.table.columns.map((column) => toInches(column.width ?? 0))
    : undefined;
  slide.addTable([...headerRow, ...body], {
    ...basePosition(node),
    objectName: node.id,
    align: "left",
    valign: "middle",
    fontFace: deck.theme.fonts.sans,
    fontSize: node.table.fontSize ?? 12,
    color: deck.theme.colors.foreground,
    border: { pt: node.table.borderWidth ?? 0.5, color: node.table.borderColor ?? deck.theme.colors.border },
    ...(colW === undefined ? {} : { colW }),
  });
}

function chartType(pptx: PptxInstance, kind: NonNullable<LayoutNode["chart"]>["kind"]): string {
  const key = kind === "line" ? "line" : kind === "pie" ? "pie" : "bar";
  return pptx.ChartType?.[key] ?? pptx.charts?.[key.toUpperCase()] ?? pptx.charts?.[key] ?? key;
}

function renderChart(slide: PptxSlide, node: LayoutNode, pptx: PptxInstance, deck: LayoutDeck): void {
  if (!node.chart) return;
  const data = node.chart.series.map((series) => ({
    name: series.name,
    labels: node.chart?.categories ?? [],
    values: series.values,
  }));
  slide.addChart(chartType(pptx, node.chart.kind), data, {
    ...basePosition(node),
    objectName: node.id,
    showTitle: Boolean(node.chart.title),
    ...(node.chart.title === undefined ? {} : { title: node.chart.title }),
    showLegend: node.chart.showLegend ?? true,
    legendPos: node.chart.legendPos ?? "b",
    chartColors: node.chart.series.map((series, index) => (
      series.color
      ?? [deck.theme.colors.chart1, deck.theme.colors.chart2, deck.theme.colors.chart3, deck.theme.colors.chart4, deck.theme.colors.chart5][index]
      ?? deck.theme.colors.primary
    )),
  });
}

export async function renderPptx(deck: LayoutDeck, options: RenderPptxOptions): Promise<PptxRenderResult> {
  const outputPath = resolve(options.outputPath);
  await mkdir(dirname(outputPath), { recursive: true });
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
  const cwd = options.cwd ? resolve(options.cwd) : process.cwd();
  for (const layoutSlide of deck.slides) {
    const slide = pptx.addSlide();
    slide.background = { color: layoutSlide.background };
    if (layoutSlide.hidden) slide.hidden = true;
    if (layoutSlide.notes) slide.addNotes(layoutSlide.notes);
    for (const node of layoutSlide.nodes) await renderNode(slide, node, pptx, deck, cwd, convertedAssets);
  }

  await pptx.writeFile({ fileName: outputPath, compression: options.compression ?? true });
  let embeddedEnvelope: OwnedSourceEnvelope | undefined;
  if (options.embeddedSource !== undefined) {
    const { document, ...metadata } = options.embeddedSource;
    const embedded = await embedDeckSpecInPptx(await readFile(outputPath), document, metadata);
    await writeFile(outputPath, embedded.bytes);
    embeddedEnvelope = embedded.envelope;
  }
  const artifacts: RenderArtifact[] = [{ path: outputPath, mediaType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" }];

  let manifestPath: string | undefined;
  if (options.writeManifest !== false) {
    manifestPath = outputPath.replace(/\.pptx$/iu, "") + ".manifest.json";
    const manifest = {
      format: "pptx-ui-manifest/v0.1",
      deckId: deck.id,
      sourceRevision: deck.sourceRevision,
      ...(embeddedEnvelope === undefined ? {} : {
        embeddedSource: true,
        embeddedSourceSchemaVersion: embeddedEnvelope.schemaVersion,
        embeddedSourceRevision: embeddedEnvelope.revision,
        embeddedSourcePayloadSha256: embeddedEnvelope.payloadSha256,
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
    ...(embeddedEnvelope === undefined ? {} : { embeddedSource: Object.freeze({
      schemaVersion: embeddedEnvelope.schemaVersion,
      revision: embeddedEnvelope.revision,
      payloadSha256: embeddedEnvelope.payloadSha256,
    }) }),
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
  if ((node.style.borderRadius ?? 0) > 0 || node.style.shadow) reasons.push("surface-effects");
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
