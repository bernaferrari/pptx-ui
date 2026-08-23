import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, extname, resolve } from "node:path";
import type { Diagnostic, LayoutDeck, LayoutNode, RenderArtifact } from "@pptx-ui/core";

export interface RenderHtmlOptions {
  outputPath: string;
  diagnostics?: Diagnostic[];
  cwd?: string;
  embedImages?: boolean;
  showFrames?: boolean;
}

function escapeHtml(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function alphaHex(color: string, opacity = 1): string {
  const alpha = Math.round(Math.max(0, Math.min(1, opacity)) * 255)
    .toString(16)
    .padStart(2, "0");
  return `#${color}${alpha}`;
}

function frameDeclarations(node: LayoutNode): string[] {
  const { frame, style } = node;
  const declarations = [
    "position:absolute",
    `left:${frame.x}px`,
    `top:${frame.y}px`,
    `width:${Math.max(0, frame.width)}px`,
    `height:${Math.max(0, frame.height)}px`,
    `opacity:${style.opacity ?? 1}`,
    `transform:rotate(${style.rotate ?? 0}deg)`,
    "transform-origin:center center",
    `z-index:${style.zIndex ?? 0}`,
  ];
  if (style.shadow) {
    const x = Math.cos((style.shadow.angle * Math.PI) / 180) * style.shadow.distance;
    const y = Math.sin((style.shadow.angle * Math.PI) / 180) * style.shadow.distance;
    declarations.push(`box-shadow:${x}px ${y}px ${style.shadow.blur}px ${alphaHex(style.shadow.color, style.shadow.opacity)}`);
  }
  return declarations;
}

function surfaceDeclarations(node: LayoutNode): string[] {
  const style = node.style;
  return [
    style.backgroundColor ? `background:#${style.backgroundColor}` : "background:transparent",
    style.borderColor && (style.borderWidth ?? 0) > 0
      ? `border:${style.borderWidth}px solid #${style.borderColor}`
      : "border:0",
    `border-radius:${style.borderRadius ?? 0}px`,
    "box-sizing:border-box",
  ];
}

function shapeDeclarations(node: LayoutNode): string[] {
  const shape = node.shape;
  if (!shape) return [];
  const declarations = [
    shape.fill ? `background:#${shape.fill}` : "background:transparent",
    shape.stroke && shape.strokeWidth > 0
      ? `border:${shape.strokeWidth}px solid #${shape.stroke}`
      : "border:0",
    "box-sizing:border-box",
  ];
  switch (shape.kind) {
    case "ellipse":
      declarations.push("border-radius:50%");
      break;
    case "roundRect":
      declarations.push(`border-radius:${node.style.borderRadius ?? 14}px`);
      break;
    case "triangle":
      declarations.push("clip-path:polygon(50% 0,100% 100%,0 100%)");
      break;
    case "diamond":
      declarations.push("clip-path:polygon(50% 0,100% 50%,50% 100%,0 50%)");
      break;
    case "hexagon":
      declarations.push("clip-path:polygon(25% 0,75% 0,100% 50%,75% 100%,25% 100%,0 50%)");
      break;
    case "chevron":
      declarations.push("clip-path:polygon(0 0,75% 0,100% 50%,75% 100%,0 100%,25% 50%)");
      break;
    default:
      declarations.push(`border-radius:${node.style.borderRadius ?? 0}px`);
  }
  return declarations;
}

function stableFragmentId(value: string): string {
  let hash = 0x811c9dc5;
  for (let index = 0; index < value.length; index += 1) {
    hash ^= value.charCodeAt(index);
    hash = Math.imul(hash, 0x01000193);
  }
  return `pptx-ui-${(hash >>> 0).toString(16)}`;
}

function renderArc(node: LayoutNode, frame: readonly string[], debug: string): string {
  if (!node.shape) return "";
  const width = Math.max(1, node.frame.width);
  const height = Math.max(1, node.frame.height);
  const inset = Math.max(0, node.shape.strokeWidth / 2);
  const path = `M ${(width - inset).toFixed(2)} ${inset.toFixed(2)} A ${(width - inset * 2).toFixed(2)} ${(height - inset * 2).toFixed(2)} 0 0 0 ${inset.toFixed(2)} ${(height - inset).toFixed(2)}`;
  return `<div class="node node-shape node-shape-arc" ${attributes(node, [...frame, ...surfaceDeclarations(node), "overflow:visible"])}><svg viewBox="0 0 ${width} ${height}" width="100%" height="100%" preserveAspectRatio="none" aria-hidden="true"><path data-shape-kind="arc" d="${path}" fill="${node.shape.fill ? `#${node.shape.fill}` : "none"}" stroke="${node.shape.stroke ? `#${node.shape.stroke}` : "none"}" stroke-width="${node.shape.strokeWidth}"/></svg>${debug}</div>`;
}

function renderLineMarkers(node: LayoutNode): { defs: string; start: string; end: string } {
  if (!node.line) return { defs: "", start: "", end: "" };
  const definitions: string[] = [];
  const marker = (kind: "triangle" | "oval", edge: "begin" | "end"): string => {
    const id = `${stableFragmentId(node.id)}-${edge}-${kind}`;
    const shape = kind === "triangle"
      ? `<path d="M 0 0 L 8 4 L 0 8 Z" fill="#${node.line?.color ?? "000000"}"/>`
      : `<circle cx="4" cy="4" r="3.25" fill="#${node.line?.color ?? "000000"}"/>`;
    definitions.push(`<marker id="${id}" viewBox="0 0 8 8" markerWidth="8" markerHeight="8" refX="4" refY="4" orient="auto-start-reverse" markerUnits="strokeWidth">${shape}</marker>`);
    return `url(#${id})`;
  };
  const start = node.line.beginArrow === "none" ? "" : marker(node.line.beginArrow, "begin");
  const end = node.line.endArrow === "none" ? "" : marker(node.line.endArrow, "end");
  return {
    defs: definitions.length > 0 ? `<defs>${definitions.join("")}</defs>` : "",
    start,
    end,
  };
}

function approximationReasons(node: LayoutNode): string[] {
  const reasons: string[] = [];
  if ((node.style.borderRadius ?? 0) > 0 || node.style.shadow) reasons.push("surface-effects");
  if (node.text) reasons.push("viewer-text-metrics");
  if (node.image) reasons.push("image-fit");
  if (node.table) reasons.push("native-table");
  if (node.chart) reasons.push("native-chart");
  return reasons;
}

function fidelityAttributes(node: LayoutNode): string[] {
  const reasons = approximationReasons(node);
  return [
    `data-preview-fidelity="${reasons.length > 0 ? "native-approximate" : "preview-equivalent"}"`,
    ...(reasons.length === 0 ? [] : [`data-preview-approximations="${reasons.join(",")}"`]),
  ];
}

function attributes(node: LayoutNode, declarations: readonly string[]): string {
  return [
    `data-node-id="${escapeHtml(node.id)}"`,
    `data-node-type="${node.type}"`,
    ...fidelityAttributes(node),
    `style="${escapeHtml(declarations.filter(Boolean).join(";"))}"`,
  ].join(" ");
}

async function imageSource(node: LayoutNode, cwd: string, embed: boolean): Promise<string> {
  if (!node.image) return "";
  if (/^data:/iu.test(node.image.src) || /^https?:/iu.test(node.image.src) || !embed) return node.image.src;
  const path = resolve(cwd, node.image.src);
  const bytes = await readFile(path);
  const extension = extname(path).toLowerCase();
  const media = extension === ".svg"
    ? "image/svg+xml"
    : extension === ".jpg" || extension === ".jpeg"
      ? "image/jpeg"
      : extension === ".webp"
        ? "image/webp"
        : "image/png";
  return `data:${media};base64,${bytes.toString("base64")}`;
}

async function renderNode(node: LayoutNode, deck: LayoutDeck, cwd: string, embed: boolean): Promise<string> {
  const debug = `<span class="debug-label">${escapeHtml(node.id)}</span>`;
  const frame = frameDeclarations(node);
  let content = "";

  if (node.type === "box") {
    content = `<div class="node node-box" ${attributes(node, [...frame, ...surfaceDeclarations(node)])}>${debug}</div>`;
  } else if (node.type === "text" && node.text) {
    const text = node.text;
    const textDeclarations = [
      `font-family:${JSON.stringify(text.fontFamily)},Arial,sans-serif`,
      `font-size:${text.fontSize}px`,
      `font-weight:${text.fontWeight}`,
      `font-style:${text.italic ? "italic" : "normal"}`,
      `line-height:${text.lineHeight}`,
      `letter-spacing:${text.letterSpacing}px`,
      `color:#${text.color}`,
      `text-align:${text.textAlign}`,
      "white-space:pre-wrap",
      "overflow:hidden",
      "box-sizing:border-box",
      "display:flex",
      `align-items:${text.verticalAlign === "middle" ? "center" : text.verticalAlign === "bottom" ? "flex-end" : "flex-start"}`,
    ];
    content = `<div class="node node-text${text.overflowed ? " node-overflow" : ""}" ${attributes(node, [...frame, ...surfaceDeclarations(node), ...textDeclarations])} data-font-family="${escapeHtml(text.fontFamily)}" data-font-weight="${text.fontWeight}" data-natural-width="${text.naturalWidth.toFixed(3)}" data-natural-height="${text.naturalHeight.toFixed(3)}"><span>${escapeHtml(text.lines.join("\n"))}</span>${debug}</div>`;
  } else if (node.type === "shape") {
    content = node.shape?.kind === "arc"
      ? renderArc(node, frame, debug)
      : `<div class="node node-shape" data-shape-kind="${escapeHtml(node.shape?.kind ?? "rect")}" ${attributes(node, [...frame, ...surfaceDeclarations(node), "overflow:visible"])}><span aria-hidden="true" style="display:block;width:100%;height:100%;${escapeHtml(shapeDeclarations(node).join(";"))}"></span>${debug}</div>`;
  } else if (node.type === "line" && node.line) {
    const { width, height } = node.frame;
    const markers = renderLineMarkers(node);
    content = `<svg class="node node-line" data-node-id="${escapeHtml(node.id)}" data-node-type="line" ${fidelityAttributes(node).join(" ")} data-line-dash="${node.line.dash}" data-begin-arrow="${node.line.beginArrow}" data-end-arrow="${node.line.endArrow}" style="${[...frame, ...surfaceDeclarations(node), "overflow:visible"].join(";")}" viewBox="0 0 ${Math.max(1, width)} ${Math.max(1, height)}" preserveAspectRatio="none">${markers.defs}<line x1="0" y1="0" x2="${width}" y2="${height}" stroke="#${node.line.color}" stroke-width="${node.line.width}" stroke-dasharray="${node.line.dash === "dash" ? "8 5" : node.line.dash === "dot" ? "2 4" : "none"}"${markers.start ? ` marker-start="${markers.start}"` : ""}${markers.end ? ` marker-end="${markers.end}"` : ""}/></svg>`;
  } else if (node.type === "image" && node.image) {
    const src = await imageSource(node, cwd, embed);
    content = `<div class="node node-image" ${attributes(node, [...frame, ...surfaceDeclarations(node)])} data-image-fit="${node.image.fit}"><img src="${escapeHtml(src)}" alt="${escapeHtml(node.image.alt)}" style="width:100%;height:100%;object-fit:${node.image.fit};display:block;border-radius:${node.style.borderRadius ?? 0}px"/>${debug}</div>`;
  } else if (node.type === "table" && node.table) {
    content = renderTable(node, deck, frame, debug);
  } else if (node.type === "chart" && node.chart) {
    content = renderChart(node, frame, debug);
  }

  const children = await Promise.all(node.children.map((child) => renderNode(child, deck, cwd, embed)));
  return `${content}${children.join("")}`;
}

function renderTable(node: LayoutNode, deck: LayoutDeck, frame: readonly string[], debug: string): string {
  const table = node.table;
  if (!table) return "";
  const fontSize = table.fontSize ?? 12;
  const borderColor = table.borderColor ?? deck.theme.colors.border;
  const borderWidth = table.borderWidth ?? 0.5;
  const headerFill = table.headerFill ?? deck.theme.colors.muted;
  const headerColor = table.headerColor ?? deck.theme.colors.mutedForeground;
  const colgroup = table.columns.length > 0
    ? `<colgroup>${table.columns.map((column) => (
      typeof column.width === "number" ? `<col style="width:${column.width}px"/>` : "<col/>"
    )).join("")}</colgroup>`
    : "";
  const header = table.header && table.columns.some((column) => column.header)
    ? `<thead><tr>${table.columns.map((column) => (
      `<th style="background:#${headerFill};color:#${headerColor};text-align:${column.align ?? "left"};font-weight:700;border-bottom:${borderWidth}px solid #${borderColor}">${escapeHtml(column.header ?? "")}</th>`
    )).join("")}</tr></thead>`
    : "";
  const body = `<tbody>${table.rows.map((row) => `<tr>${row.map((cell) => {
    const styles = [
      `text-align:${cell.align ?? "left"}`,
      cell.bold ? "font-weight:700" : "",
      cell.fill ? `background:#${cell.fill}` : "",
      cell.color ? `color:#${cell.color}` : "",
      `border-bottom:${borderWidth}px solid #${borderColor}`,
    ].filter(Boolean).join(";");
    return `<td style="${styles}">${escapeHtml(cell.text)}</td>`;
  }).join("")}</tr>`).join("")}</tbody>`;
  return `<div class="node node-table" ${attributes(node, [...frame, ...surfaceDeclarations(node), "overflow:hidden"])}>${debug}<table data-native="table" data-font-size="${fontSize}" data-header-fill="${headerFill}" data-header-color="${headerColor}" data-border-color="${borderColor}" style="width:100%;height:100%;border-collapse:collapse;table-layout:fixed;font-family:${escapeHtml(JSON.stringify(deck.theme.fonts.sans))},Arial,sans-serif;font-size:${fontSize}px;line-height:1.35;color:#${deck.theme.colors.foreground};border:${borderWidth}px solid #${borderColor}">${colgroup}${header}${body}</table></div>`;
}

function chartPalette(node: LayoutNode): string[] {
  return (node.chart?.series ?? []).map((series) => series.color ?? "176B68");
}

interface ChartGeometry {
  readonly l: number;
  readonly r: number;
  readonly t: number;
  readonly b: number;
  readonly legendPos: "b" | "t" | "l" | "r";
  readonly sideLegendWidth: number;
}

function chartGeometry(
  width: number,
  chart: NonNullable<LayoutNode["chart"]>,
  base: { l: number; r: number; b: number },
): ChartGeometry {
  const legendPos = chart.legendPos ?? "b";
  const titleHeight = chart.title ? 22 : 6;
  const showLegend = chart.showLegend !== false;
  const sideLegendWidth = showLegend && (legendPos === "l" || legendPos === "r")
    ? Math.min(112, Math.max(72, width * 0.24))
    : 0;
  return {
    l: base.l + (showLegend && legendPos === "l" ? sideLegendWidth : 0),
    r: base.r + (showLegend && legendPos === "r" ? sideLegendWidth : 0),
    t: titleHeight + (showLegend && legendPos === "t" ? 20 : 0),
    b: base.b + (showLegend && legendPos === "b" ? 22 : 0),
    legendPos,
    sideLegendWidth,
  };
}

function renderBarChart(width: number, height: number, node: LayoutNode): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = chartPalette(node);
  const pad = chartGeometry(width, chart, { l: 28, r: 10, b: 20 });
  const plotW = Math.max(1, width - pad.l - pad.r);
  const plotH = Math.max(1, height - pad.t - pad.b);
  const categories = chart.categories;
  const seriesCount = Math.max(1, chart.series.length);
  const groupW = plotW / Math.max(1, categories.length);
  const barW = Math.max(4, (groupW * 0.64) / seriesCount);
  const allValues = chart.series.flatMap((series) => series.values);
  const max = Math.max(1, ...allValues);
  const bars = chart.series.flatMap((series, seriesIndex) => series.values.map((value, categoryIndex) => {
    const barH = (Math.max(0, value) / max) * plotH;
    const x = pad.l + categoryIndex * groupW + (groupW - barW * seriesCount) / 2 + seriesIndex * barW;
    const y = pad.t + plotH - barH;
    return `<rect class="chart-bar" data-series="${escapeHtml(series.name)}" x="${x.toFixed(2)}" y="${y.toFixed(2)}" width="${barW.toFixed(2)}" height="${Math.max(0.5, barH).toFixed(2)}" rx="2" fill="#${colors[seriesIndex] ?? "176B68"}"/>`;
  }));
  const labels = categories.map((category, index) => {
    const x = pad.l + index * groupW + groupW / 2;
    return `<text x="${x.toFixed(2)}" y="${(pad.t + plotH + 14).toFixed(2)}" text-anchor="middle" fill="#5B6B7C" font-size="10">${escapeHtml(category)}</text>`;
  });
  return `${chartChrome(width, height, pad, chart, colors)}${bars.join("")}${labels.join("")}`;
}

function renderLineChart(width: number, height: number, node: LayoutNode): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = chartPalette(node);
  const pad = chartGeometry(width, chart, { l: 28, r: 10, b: 20 });
  const plotW = Math.max(1, width - pad.l - pad.r);
  const plotH = Math.max(1, height - pad.t - pad.b);
  const categories = chart.categories;
  const allValues = chart.series.flatMap((series) => series.values);
  const max = Math.max(1, ...allValues);
  const step = categories.length > 1 ? plotW / (categories.length - 1) : 0;
  const polylines = chart.series.map((series, seriesIndex) => {
    const points = series.values.map((value, index) => {
      const x = pad.l + index * step;
      const y = pad.t + plotH - (Math.max(0, value) / max) * plotH;
      return `${x.toFixed(2)},${y.toFixed(2)}`;
    }).join(" ");
    const dots = series.values.map((value, index) => {
      const x = pad.l + index * step;
      const y = pad.t + plotH - (Math.max(0, value) / max) * plotH;
      return `<circle cx="${x.toFixed(2)}" cy="${y.toFixed(2)}" r="3" fill="#${colors[seriesIndex] ?? "176B68"}"/>`;
    }).join("");
    return `<polyline fill="none" stroke="#${colors[seriesIndex] ?? "176B68"}" stroke-width="2.25" stroke-linejoin="round" stroke-linecap="round" points="${points}"/>${dots}`;
  });
  const labels = categories.map((category, index) => {
    const x = pad.l + index * step;
    return `<text x="${x.toFixed(2)}" y="${(pad.t + plotH + 14).toFixed(2)}" text-anchor="middle" fill="#5B6B7C" font-size="10">${escapeHtml(category)}</text>`;
  });
  return `${chartChrome(width, height, pad, chart, colors)}${polylines.join("")}${labels.join("")}`;
}

function renderPieChart(width: number, height: number, node: LayoutNode): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = chartPalette(node);
  const pad = chartGeometry(width, chart, { l: 12, r: 12, b: 8 });
  const cx = pad.l + (width - pad.l - pad.r) / 2;
  const cy = pad.t + (height - pad.t - pad.b) / 2;
  const radius = Math.max(12, Math.min(width - pad.l - pad.r, height - pad.t - pad.b) / 2 - 8);
  const values = chart.series[0]?.values ?? [];
  const total = values.reduce((sum, value) => sum + Math.max(0, value), 0) || 1;
  let angle = -Math.PI / 2;
  const slices = values.map((value, index) => {
    const slice = (Math.max(0, value) / total) * Math.PI * 2;
    const start = angle;
    angle += slice;
    const x1 = cx + Math.cos(start) * radius;
    const y1 = cy + Math.sin(start) * radius;
    const x2 = cx + Math.cos(angle) * radius;
    const y2 = cy + Math.sin(angle) * radius;
    const large = slice > Math.PI ? 1 : 0;
    const color = colors[index] ?? colors[0] ?? "176B68";
    return `<path d="M ${cx.toFixed(2)} ${cy.toFixed(2)} L ${x1.toFixed(2)} ${y1.toFixed(2)} A ${radius.toFixed(2)} ${radius.toFixed(2)} 0 ${large} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} Z" fill="#${color}"/>`;
  });
  return `${chartChrome(width, height, pad, chart, colors)}${slices.join("")}`;
}

function chartChrome(
  width: number,
  height: number,
  geometry: ChartGeometry,
  chart: NonNullable<LayoutNode["chart"]>,
  colors: readonly string[],
): string {
  const title = chart.title
    ? `<text x="${(width / 2).toFixed(2)}" y="14" text-anchor="middle" fill="#142231" font-size="11" font-weight="700">${escapeHtml(chart.title)}</text>`
    : "";
  if (chart.showLegend === false) return title;
  const position = geometry.legendPos;
  const horizontal = position === "t" || position === "b";
  const itemWidth = Math.max(72, Math.min(140, width / Math.max(1, chart.series.length)));
  const items = chart.series.map((series, index) => {
    const x = horizontal
      ? 16 + index * itemWidth
      : position === "l"
        ? 6
        : width - geometry.sideLegendWidth + 6;
    const y = horizontal
      ? position === "t"
        ? (chart.title ? 24 : 4)
        : height - 14
      : geometry.t + index * 17;
    return `<rect x="${x}" y="${y}" width="8" height="8" rx="2" fill="#${colors[index] ?? "176B68"}"/><text x="${x + 12}" y="${y + 8}" fill="#5B6B7C" font-size="9">${escapeHtml(series.name)}</text>`;
  });
  return `${title}<g class="chart-legend" data-legend-position="${position}">${items.join("")}</g>`;
}

function renderChart(node: LayoutNode, frame: readonly string[], debug: string): string {
  const chart = node.chart;
  if (!chart) return "";
  const width = Math.max(1, node.frame.width);
  const height = Math.max(1, node.frame.height);
  const seriesNames = chart.series.map((series) => series.name).join(",");
  const plot = chart.kind === "pie"
    ? renderPieChart(width, height, node)
    : chart.kind === "line"
      ? renderLineChart(width, height, node)
      : renderBarChart(width, height, node);
  return `<div class="node node-chart" ${attributes(node, [...frame, ...surfaceDeclarations(node), "overflow:hidden"])}>${debug}<svg data-native="chart" data-chart-kind="${escapeHtml(chart.kind)}" data-chart-series="${escapeHtml(seriesNames)}" data-chart-legend="${chart.showLegend === false ? "off" : chart.legendPos ?? "b"}" viewBox="0 0 ${width} ${height}" width="100%" height="100%" preserveAspectRatio="xMidYMid meet">${plot}</svg></div>`;
}

function diagnosticsForSlide(diagnostics: readonly Diagnostic[], slideId: string): string {
  const selected = diagnostics.filter((diagnostic) => diagnostic.slideId === slideId);
  if (selected.length === 0) return "";
  const errors = selected.filter((diagnostic) => diagnostic.severity === "error").length;
  const warnings = selected.filter((diagnostic) => diagnostic.severity === "warning").length;
  return `<span class="status ${errors ? "status-error" : "status-warning"}">${errors} errors · ${warnings} warnings</span>`;
}

function slideFidelityAttributes(slide: LayoutDeck["slides"][number]): string {
  const reasons = slide.hidden || slide.notes ? ["native-slide-state"] : [];
  return [
    `data-slide-hidden="${slide.hidden ? "true" : "false"}"`,
    `data-has-notes="${slide.notes ? "true" : "false"}"`,
    `data-preview-fidelity="${reasons.length > 0 ? "native-approximate" : "preview-equivalent"}"`,
    ...(reasons.length === 0 ? [] : [`data-preview-approximations="${reasons.join(",")}"`]),
  ].join(" ");
}

export async function renderHtml(deck: LayoutDeck, options: RenderHtmlOptions): Promise<RenderArtifact> {
  const outputPath = resolve(options.outputPath);
  await mkdir(dirname(outputPath), { recursive: true });
  const diagnostics = options.diagnostics ?? [];
  const cwd = options.cwd ? resolve(options.cwd) : process.cwd();
  const embed = options.embedImages ?? true;
  const slides: string[] = [];

  for (let index = 0; index < deck.slides.length; index += 1) {
    const slide = deck.slides[index];
    if (!slide) continue;
    const nodes = await Promise.all(slide.nodes.map((node) => renderNode(node, deck, cwd, embed)));
    const flags = [slide.hidden ? "Hidden" : "", slide.notes ? "Notes" : ""].filter(Boolean);
    slides.push(`
      <section class="slide-card${slide.hidden ? " slide-card-hidden" : ""}" id="preview-${escapeHtml(slide.id)}" ${slideFidelityAttributes(slide)}>
        <header><div><strong>${String(index + 1).padStart(2, "0")}</strong><span>${escapeHtml(slide.title ?? slide.id)}</span>${flags.length > 0 ? `<span class="slide-flags">${escapeHtml(flags.join(" · "))}</span>` : ""}</div>${diagnosticsForSlide(diagnostics, slide.id)}</header>
        <div class="slide-frame" style="--sw:${slide.size.width};--sh:${slide.size.height}"><div class="slide" style="width:${slide.size.width}px;height:${slide.size.height}px;background:#${slide.background}">${nodes.join("")}</div></div>
        ${slide.notes ? `<aside class="slide-notes" data-native="notes" hidden>${escapeHtml(slide.notes)}</aside>` : ""}
      </section>`);
  }

  const errorCount = diagnostics.filter((diagnostic) => diagnostic.severity === "error").length;
  const warningCount = diagnostics.filter((diagnostic) => diagnostic.severity === "warning").length;
  const health = errorCount > 0
    ? `${errorCount} errors`
    : warningCount > 0
      ? `${warningCount} warnings`
      : "clean";
  const html = `<!doctype html>
<html lang="${escapeHtml(deck.metadata.language)}">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>${escapeHtml(deck.metadata.title ?? "PPTX UI Preview")}</title>
<style>
:root{color-scheme:dark;font-family:Inter,ui-sans-serif,system-ui,Arial,sans-serif;background:#0c121a;color:#edf4fa}
*{box-sizing:border-box}body{margin:0;background:radial-gradient(circle at 18% -10%,#1a2a3c 0,#0c121a 46%,#080c11 100%);min-height:100vh}
.toolbar{position:sticky;top:0;z-index:999;display:flex;align-items:center;justify-content:space-between;gap:16px;padding:16px 24px;background:#0c121af2;border-bottom:1px solid #ffffff14;backdrop-filter:blur(18px)}
.toolbar h1{font-size:15px;margin:0;letter-spacing:-.01em}.toolbar p{font-size:12px;color:#93a6b8;margin:4px 0 0}.debug-toggle-input{position:fixed;width:1px;height:1px;opacity:0;pointer-events:none}.debug-toggle-control{display:inline-flex;align-items:center;min-height:32px;background:#172536;border:1px solid #ffffff1f;color:#edf4fa;border-radius:999px;padding:8px 13px;cursor:pointer;font:12px/1 Inter,Arial,sans-serif}.debug-toggle-input:focus-visible~.toolbar .debug-toggle-control{outline:2px solid #7dd3fc;outline-offset:2px}
main{display:grid;gap:32px;padding:32px 24px 48px;justify-content:center}
.slide-card{width:min(100%,1040px)}.slide-card header{display:flex;justify-content:space-between;align-items:center;min-height:22px;margin:0 0 12px;color:#9cb0c1;font-size:12px}.slide-card header div{display:flex;gap:10px;align-items:center}.slide-card header strong{font-variant-numeric:tabular-nums;color:#dce8f3}
.slide-card-hidden .slide-frame{opacity:.76}.slide-flags{border:1px solid #ffffff26;border-radius:999px;padding:2px 7px;color:#d4bd8c;font-size:10px;text-transform:uppercase;letter-spacing:.06em}
.slide-frame{container-type:inline-size;width:100%;aspect-ratio:var(--sw)/var(--sh);position:relative;overflow:hidden;border-radius:14px;box-shadow:0 28px 80px #0007;border:1px solid #ffffff18}
.slide{position:absolute;top:0;left:0;overflow:hidden;transform-origin:top left;transform:scale(calc(100cqi / var(--sw)))}
.node-table table{width:100%;height:100%}.node-table th,.node-table td{padding:7px 10px;border-bottom:1px solid #d5dee7;vertical-align:middle}.node-table th{letter-spacing:.02em}
.node-chart{background:transparent}
.status{border-radius:999px;padding:5px 9px;border:1px solid}.status-warning{color:#ffc36b;border-color:#8d6427}.status-error{color:#ff8790;border-color:#914047}
.debug-label{display:none;position:absolute;top:1px;left:1px;background:#ff2b6acc;color:#fff;font:9px/1.2 ui-monospace,monospace;padding:2px 4px;border-radius:2px;z-index:99999;pointer-events:none}.debug-toggle-input:checked~main .debug-label{display:block}.debug-toggle-input:checked~main .node{outline:1px dashed #ff2b6a88;outline-offset:-1px}.node-overflow{outline:3px solid #ff334f!important}
@media(max-width:1050px){main{padding:18px}.slide-card{max-width:100%}}
</style>
</head>
<body>
<input class="debug-toggle-input" id="pptx-ui-debug-toggle" type="checkbox"${options.showFrames ? " checked" : ""}/>
<div class="toolbar"><div><h1>${escapeHtml(deck.metadata.title ?? "PPTX UI Preview")}</h1><p>${deck.slides.length} slides · ${escapeHtml(deck.compatibility)} · ${health}</p></div><label class="debug-toggle-control" for="pptx-ui-debug-toggle">Toggle frames</label></div>
<main>${slides.join("\n")}</main>
</body>
</html>`;
  await writeFile(outputPath, html, "utf8");
  return { path: outputPath, mediaType: "text/html" };
}
