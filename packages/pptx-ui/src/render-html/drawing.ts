import { chartSummary, revealFrames, slideAccessibility } from "@pptx-ui/core";
type ImageResolver = (node: LayoutNode) => Promise<string>;
import {
  arrowHeadSize,
  shapeArc,
  shapePolygon,
  resolveEdges,
  connectorDashArray,
  connectorHead,
  connectorHeadTrim,
  flattenConnectorPath,
  trimConnectorPath,
  resolveStringToken,
  tableColumnWidths,
} from "@pptx-ui/core";
import type {
  ConnectorArrow,
  ConnectorArrowSize,
  ConnectorPathCommand,
  Diagnostic,
  LayoutDeck,
  LayoutNode,
} from "@pptx-ui/core";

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
  return `#${safeHexColor(color)}${alpha}`;
}

/** A paint's own alpha, separate from whole-node `opacity`. */
/**
 * Rich text draws the laid-out lines exactly as measured: each line is a block,
 * list markers sit in the hanging indent, and runs keep their own weight, slant,
 * decoration and color. Links are real anchors.
 */
function richTextMarkup(text: NonNullable<LayoutNode["text"]>): string {
  const paragraphs = text.paragraphs ?? [];
  const lines = text.lineRuns ?? [];
  return lines
    .map((line, index) => {
      const paragraph = paragraphs[line.paragraph];
      if (!paragraph) return "";
      const gap = index > 0 && lines[index - 1]!.paragraph !== line.paragraph ? (text.paragraphGap ?? 0) : 0;
      const marker =
        line.first && paragraph.list
          ? `<span class="rich-marker" aria-hidden="true" style="left:${paragraph.marginLeft - paragraph.indent}px;width:${paragraph.indent}px">${escapeHtml(paragraph.list.marker)}</span>`
          : "";
      const runs = line.segments
        .map((segment) => {
          const run = paragraph.runs[segment.run];
          if (!run) return escapeHtml(segment.text);
          const decorations = [run.underline ? "underline" : "", run.strike ? "line-through" : ""].filter(Boolean);
          const style = [
            `font-family:${JSON.stringify(run.fontFamily)},Arial,sans-serif`,
            `font-weight:${run.fontWeight}`,
            `font-style:${run.italic ? "italic" : "normal"}`,
            `color:${paintColor(run.color, run.colorOpacity)}`,
            ...(decorations.length > 0 ? [`text-decoration:${decorations.join(" ")}`] : []),
          ].join(";");
          const inner = escapeHtml(segment.text);
          return run.href === undefined
            ? `<span style="${escapeHtml(style)}">${inner}</span>`
            : `<a href="${escapeHtml(run.href)}" target="_blank" rel="noreferrer" style="${escapeHtml(style)}">${inner}</a>`;
        })
        .join("");
      return `<span class="rich-line" style="padding-left:${paragraph.marginLeft}px${gap > 0 ? `;margin-top:${gap}px` : ""}">${marker}${runs || "&#8203;"}</span>`;
    })
    .join("");
}

function paintColor(color: string, alpha: number | undefined): string {
  return alpha === undefined || alpha >= 1 ? `#${safeHexColor(color)}` : alphaHex(color, alpha);
}

function opacityAttribute(name: string, alpha: number | undefined): string {
  return alpha === undefined || alpha >= 1 ? "" : ` ${name}="${Math.max(0, alpha)}"`;
}

function safeTextAlign(value: string | undefined): "left" | "center" | "right" | "justify" {
  return value === "center" || value === "right" || value === "justify" ? value : "left";
}

function safeTableBorders(value: string | undefined): "rows" | "grid" | "none" {
  return value === "grid" || value === "none" ? value : "rows";
}

function safeLegendPosition(value: string | undefined): "b" | "t" | "l" | "r" {
  return value === "t" || value === "l" || value === "r" ? value : "b";
}

/** Keep user-provided theme values from becoming CSS/attribute syntax. */
function safeHexColor(value: string, fallback = "000000"): string {
  const stripped = value.trim().replace(/^#/, "").toUpperCase();
  if (/^[0-9A-F]{6}$/u.test(stripped)) return stripped;
  if (/^[0-9A-F]{3}$/u.test(stripped))
    return stripped
      .split("")
      .map((part) => part + part)
      .join("");
  return fallback;
}

function frameDeclarations(node: LayoutNode, parentOrigin: { x: number; y: number } = { x: 0, y: 0 }): string[] {
  const { frame, style } = node;
  const declarations = [
    "position:absolute",
    `left:${frame.x - parentOrigin.x}px`,
    `top:${frame.y - parentOrigin.y}px`,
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
    declarations.push(
      `box-shadow:${x}px ${y}px ${style.shadow.blur}px ${alphaHex(style.shadow.color, style.shadow.opacity)}`,
    );
  }
  return declarations;
}

function surfaceDeclarations(node: LayoutNode): string[] {
  const style = node.style;
  return [
    style.backgroundColor
      ? `background:${paintColor(style.backgroundColor, style.backgroundOpacity)}`
      : "background:transparent",
    style.borderColor && (style.borderWidth ?? 0) > 0
      ? `border:${style.borderWidth}px solid ${paintColor(style.borderColor, style.borderOpacity)}`
      : "border:0",
    `border-radius:${style.borderRadius ?? 0}px`,
    "box-sizing:border-box",
  ];
}

function renderShape(node: LayoutNode, frame: readonly string[], debug: string): string {
  const shape = node.shape;
  if (!shape) return "";
  const width = Math.max(0.01, node.frame.width);
  const height = Math.max(0.01, node.frame.height);
  const radius = Math.min(node.style.borderRadius ?? (shape.kind === "roundRect" ? 14 : 0), width / 2, height / 2);
  const polygon = shapePolygon(shape.kind, width, height);
  const paint = `fill="${shape.fill ? `#${safeHexColor(shape.fill)}` : "none"}"${opacityAttribute("fill-opacity", node.style.backgroundOpacity)} stroke="${shape.stroke ? `#${safeHexColor(shape.stroke)}` : "none"}"${opacityAttribute("stroke-opacity", node.style.borderOpacity)} stroke-width="${shape.strokeWidth}"`;
  const mark = polygon
    ? `<polygon points="${polygon.map(({ x, y }) => `${x},${y}`).join(" ")}" ${paint}/>`
    : shape.kind === "arc"
      ? `<path d="${svgPathData(shapeArc({ x: 0, y: 0, width, height }, shape.strokeWidth), { x: 0, y: 0 })}" ${paint}/>`
      : shape.kind === "ellipse"
        ? `<ellipse cx="${width / 2}" cy="${height / 2}" rx="${width / 2}" ry="${height / 2}" ${paint}/>`
        : `<rect width="${width}" height="${height}" rx="${Math.max(0, radius)}" ${paint}/>`;
  const shadow = node.style.shadow;
  const shadowFilter = shadow
    ? `filter:drop-shadow(${Math.cos((shadow.angle * Math.PI) / 180) * shadow.distance}px ${Math.sin((shadow.angle * Math.PI) / 180) * shadow.distance}px ${shadow.blur}px ${alphaHex(shadow.color, shadow.opacity)})`
    : "";
  const declarations = [...frame.filter((value) => !value.startsWith("box-shadow:")), shadowFilter];
  return `<div class="node node-shape" data-shape-kind="${escapeHtml(shape.kind)}" ${attributes(node, declarations)}><svg viewBox="0 0 ${width} ${height}" width="100%" height="100%" style="display:block;overflow:visible" aria-hidden="true">${mark}</svg>${debug}</div>`;
}

function approximationReasons(node: LayoutNode): string[] {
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

function svgPathData(path: readonly ConnectorPathCommand[], origin: { x: number; y: number }): string {
  const f = (value: number) => value.toFixed(2);
  return path
    .map((command) => {
      switch (command.op) {
        case "move":
          return `M ${f(command.x - origin.x)} ${f(command.y - origin.y)}`;
        case "line":
          return `L ${f(command.x - origin.x)} ${f(command.y - origin.y)}`;
        case "quad":
          return `Q ${f(command.cx - origin.x)} ${f(command.cy - origin.y)} ${f(command.x - origin.x)} ${f(command.y - origin.y)}`;
        case "cubic":
          return `C ${f(command.c1x - origin.x)} ${f(command.c1y - origin.y)} ${f(command.c2x - origin.x)} ${f(command.c2y - origin.y)} ${f(command.x - origin.x)} ${f(command.y - origin.y)}`;
      }
    })
    .join(" ");
}

/** SVG for both arrowheads of a path, drawn from core's shared head shapes so every renderer matches. */
function svgArrowHeads(
  path: readonly ConnectorPathCommand[],
  begin: ConnectorArrow,
  end: ConnectorArrow,
  arrowSize: ConnectorArrowSize,
  color: string,
  lineWidth: number,
  origin: { x: number; y: number },
): string {
  const draw = (kind: ConnectorArrow, which: "begin" | "end"): string => {
    const head = connectorHead(kind, path, which, arrowSize, lineWidth);
    if (!head) return "";
    const stroke = `stroke="#${safeHexColor(color)}" stroke-width="${head.strokeWidth.toFixed(2)}" stroke-linecap="round" stroke-linejoin="round"`;
    if (head.circle)
      return `<circle cx="${(head.circle.cx - origin.x).toFixed(2)}" cy="${(head.circle.cy - origin.y).toFixed(2)}" r="${head.circle.r.toFixed(2)}" fill="#${safeHexColor(color)}" ${stroke}/>`;
    const points = head.points
      .map((point) => `${(point.x - origin.x).toFixed(2)},${(point.y - origin.y).toFixed(2)}`)
      .join(" ");
    return head.closed
      ? `<polygon points="${points}" fill="#${safeHexColor(color)}" ${stroke}/>`
      : `<polyline points="${points}" fill="none" ${stroke}/>`;
  };
  return draw(begin, "begin") + draw(end, "end");
}

/** The visible stroke: trimmed to sit under its heads, dashed for round caps. */
function svgStroke(
  path: readonly ConnectorPathCommand[],
  begin: ConnectorArrow,
  end: ConnectorArrow,
  arrowSize: ConnectorArrowSize,
  dash: "solid" | "dash" | "dot" | undefined,
  color: string,
  lineWidth: number,
  origin: { x: number; y: number },
): string {
  const trimmed = trimConnectorPath(
    path,
    connectorHeadTrim(begin, arrowSize, lineWidth),
    connectorHeadTrim(end, arrowSize, lineWidth),
  );
  const pattern = connectorDashArray(dash, lineWidth);
  const dashArray = pattern.length ? pattern.map((value) => Number(value.toFixed(3))).join(" ") : "none";
  return `<path d="${svgPathData(trimmed, origin)}" fill="none" stroke="#${safeHexColor(color)}" stroke-width="${lineWidth}" stroke-dasharray="${dashArray}" stroke-linecap="round" stroke-linejoin="round"/>`;
}

function renderConnector(
  node: LayoutNode,
  deck: LayoutDeck,
  parentOrigin: { x: number; y: number } = { x: 0, y: 0 },
): string {
  const connector = node.connector;
  if (
    !connector ||
    connector.x1 === undefined ||
    connector.y1 === undefined ||
    connector.x2 === undefined ||
    connector.y2 === undefined
  )
    return "";
  // Mirror render-pptx: resolve token refs against the deck theme and strip
  // one leading "#" so "#FF0000" cannot yield stroke="##FF0000".
  const color = resolveStringToken(deck.theme, connector.color, deck.theme.colors.mutedForeground).replace(/^#/, "");
  const safeColor = safeHexColor(color, safeHexColor(deck.theme.colors.foreground));
  const width = connector.width;
  const path = connector.path ?? [
    { op: "move" as const, x: connector.x1, y: connector.y1 },
    { op: "line" as const, x: connector.x2, y: connector.y2 },
  ];
  const head = arrowHeadSize(connector.arrowSize, width);
  const flat = flattenConnectorPath(path);
  const pad = head + width;
  const minX = Math.min(...flat.map((point) => point.x)) - pad;
  const minY = Math.min(...flat.map((point) => point.y)) - pad;
  const maxX = Math.max(...flat.map((point) => point.x)) + pad;
  const maxY = Math.max(...flat.map((point) => point.y)) + pad;
  const origin = { x: minX, y: minY };
  const heads = svgArrowHeads(
    path,
    connector.beginArrow,
    connector.endArrow,
    connector.arrowSize,
    safeColor,
    width,
    origin,
  );
  const midpoint = connector.labelPoint ?? {
    x: (connector.x1 + connector.x2) / 2,
    y: (connector.y1 + connector.y2) / 2,
  };
  const theme = deck.theme.colors;
  const swatch = (value: string) =>
    safeHexColor(resolveStringToken(deck.theme, value, value).replace(/^#/, ""), "FFFFFF");
  const label = connector.label
    ? `<span class="node node-connector-label" data-node-id="${escapeHtml(`${node.id}:label`)}" style="position:absolute;left:${(midpoint.x - parentOrigin.x).toFixed(2)}px;top:${(midpoint.y - parentOrigin.y).toFixed(2)}px;transform:translate(-50%,-50%);font-size:10px;font-weight:700;color:#${swatch(theme.mutedForeground)};background:#${swatch(theme.background)};border:0.75px solid #${swatch(theme.border)};padding:2px 8px;border-radius:999px;white-space:nowrap;z-index:${(node.style.zIndex ?? 0) + 2};opacity:${node.style.opacity ?? 1}">${escapeHtml(connector.label)}</span>`
    : "";
  return `<svg class="node node-connector" data-node-id="${escapeHtml(node.id)}" data-node-type="connector" ${fidelityAttributes(node).join(" ")} data-connector-routing="${escapeHtml(connector.routing)}" data-line-dash="${escapeHtml(connector.dash ?? "solid")}" data-begin-arrow="${escapeHtml(connector.beginArrow)}" data-end-arrow="${escapeHtml(connector.endArrow)}" data-arrow-size="${escapeHtml(connector.arrowSize)}" style="position:absolute;left:${(minX - parentOrigin.x).toFixed(2)}px;top:${(minY - parentOrigin.y).toFixed(2)}px;width:${Math.max(1, Math.ceil(maxX - minX))}px;height:${Math.max(1, Math.ceil(maxY - minY))}px;overflow:visible;opacity:${node.style.opacity ?? 1};z-index:${(node.style.zIndex ?? 0) + 1};pointer-events:none">${svgStroke(path, connector.beginArrow, connector.endArrow, connector.arrowSize, connector.dash, safeColor, width, origin)}${heads}</svg>${label}`;
}

async function renderNode(
  node: LayoutNode,
  deck: LayoutDeck,
  imageSource: ImageResolver,
  parentOrigin: { x: number; y: number } = { x: 0, y: 0 },
): Promise<string> {
  const debug = `<span class="debug-label">${escapeHtml(node.id)}</span>`;
  const frame = frameDeclarations(node, parentOrigin);
  let content = "";
  if (node.type === "box" || node.type === "group") {
    const childMarkup = (
      await Promise.all(
        node.children.map((child) => renderNode(child, deck, imageSource, { x: node.frame.x, y: node.frame.y })),
      )
    ).join("");
    content = `<div class="node node-box${node.type === "group" ? " node-group" : ""}" data-node-type="${node.type}" ${attributes(node, [...frame, ...surfaceDeclarations(node)])}>${childMarkup}${debug}</div>`;
  } else if (node.type === "connector" && node.connector) {
    content = node.connector ? renderConnector(node, deck, parentOrigin) : "";
  } else if (node.type === "text" && node.text) {
    const text = node.text;
    const padding = resolveEdges(node.style.padding);
    const textDeclarations = [
      `padding:${padding.top}px ${padding.right}px ${padding.bottom}px ${padding.left}px`,
      `font-family:${JSON.stringify(text.fontFamily)},Arial,sans-serif`,
      ...(text.direction === "rtl" ? ["direction:rtl", "unicode-bidi:plaintext"] : []),
      `font-size:${text.fontSize}px`,
      `font-weight:${text.fontWeight}`,
      `font-style:${text.italic ? "italic" : "normal"}`,
      `line-height:${text.lineHeight}`,
      `letter-spacing:${text.letterSpacing}px`,
      `color:${paintColor(text.color, text.colorOpacity)}`,
      `text-align:${safeTextAlign(text.textAlign)}`,
      "white-space:pre-wrap",
      "overflow:hidden",
      "box-sizing:border-box",
      "display:flex",
      `align-items:${text.verticalAlign === "middle" ? "center" : text.verticalAlign === "bottom" ? "flex-end" : "flex-start"}`,
    ];
    const body = text.paragraphs === undefined ? escapeHtml(text.lines.join("\n")) : richTextMarkup(text);
    content = `<div class="node node-text${text.overflowed ? " node-overflow" : ""}" ${attributes(node, [...frame, ...surfaceDeclarations(node), ...textDeclarations])} data-font-family="${escapeHtml(text.fontFamily)}" data-font-weight="${text.fontWeight}" data-natural-width="${text.naturalWidth.toFixed(3)}" data-natural-height="${text.naturalHeight.toFixed(3)}"><span>${body}</span>${debug}</div>`;
  } else if (node.type === "shape") {
    content = renderShape(node, frame, debug);
  } else if (node.type === "line" && node.line) {
    const { width, height } = node.frame;
    const linePath = [
      { op: "move" as const, x: 0, y: 0 },
      { op: "line" as const, x: width, y: height },
    ];
    const heads = svgArrowHeads(
      linePath,
      node.line.beginArrow,
      node.line.endArrow,
      node.line.arrowSize,
      node.line.color,
      node.line.width,
      { x: 0, y: 0 },
    );
    content = `<svg class="node node-line" data-node-id="${escapeHtml(node.id)}" data-node-type="line" ${fidelityAttributes(node).join(" ")} data-line-dash="${escapeHtml(node.line.dash)}" data-begin-arrow="${escapeHtml(node.line.beginArrow)}" data-end-arrow="${escapeHtml(node.line.endArrow)}" style="${escapeHtml([...frame, `width:${Math.max(1, width)}px`, `height:${Math.max(1, height)}px`, "overflow:visible"].join(";"))}" viewBox="0 0 ${Math.max(1, width)} ${Math.max(1, height)}">${svgStroke(linePath, node.line.beginArrow, node.line.endArrow, node.line.arrowSize, node.line.dash, node.line.color, node.line.width, { x: 0, y: 0 })}${heads}</svg>`;
  } else if (node.type === "image" && node.image) {
    const src = await imageSource(node);
    content = `<div class="node node-image" ${attributes(node, [...frame, ...surfaceDeclarations(node)])} data-image-fit="${escapeHtml(node.image.fit)}"><img src="${escapeHtml(src)}" alt="${node.image.decorative ? "" : escapeHtml(node.image.alt)}"${node.image.decorative ? ' aria-hidden="true"' : ""} style="width:100%;height:100%;object-fit:${["cover", "contain", "fill"].includes(node.image.fit) ? node.image.fit : "cover"};display:block;border-radius:${node.style.borderRadius ?? 0}px"/>${debug}</div>`;
  } else if (node.type === "table" && node.table) {
    content = renderTable(node, deck, frame, debug);
  } else if (node.type === "chart" && node.chart) {
    content = renderChart(node, frame, debug, themeChartPalette(deck), node.chart.ink ?? deck.theme.colors.foreground);
  }

  const children =
    node.type === "connector" || node.type === "box" || node.type === "group"
      ? []
      : await Promise.all(node.children.map((child) => renderNode(child, deck, imageSource, parentOrigin)));
  return `${content}${children.join("")}`;
}

function renderTable(node: LayoutNode, deck: LayoutDeck, frame: readonly string[], debug: string): string {
  const table = node.table;
  if (!table) return "";
  const fontSize = table.fontSize ?? 12;
  const borderColor = safeHexColor(table.borderColor ?? deck.theme.colors.border, "D9E0E5");
  const borderWidth = table.borderWidth ?? 0.75;
  const borders = safeTableBorders(table.borders);
  const filledHeader = table.headerFill !== undefined;
  const headerFill = table.headerFill === undefined ? undefined : safeHexColor(table.headerFill, "EEF1F4");
  const headerColor = safeHexColor(table.headerColor ?? deck.theme.colors.mutedForeground, "626F7C");
  const stripeFill = safeHexColor(deck.theme.colors.muted, "EEF1F4");
  const foreground = safeHexColor(deck.theme.colors.foreground, "152536");
  const rule = `${borderWidth}px solid #${borderColor}`;
  const edges = (bottom: string): string[] =>
    borders === "grid" ? [`border:${rule}`] : borders === "rows" ? [`border-bottom:${bottom}`] : [];
  const columnCount = Math.max(table.columns.length, ...table.rows.map((row) => row.length));
  const widths = tableColumnWidths(table.columns, columnCount, node.frame.width);
  const colgroup =
    columnCount > 0 && node.frame.width > 0
      ? `<colgroup>${widths.map((value) => `<col style="width:${((value / node.frame.width) * 100).toFixed(4)}%"/>`).join("")}</colgroup>`
      : "";
  const header =
    table.header && table.columns.some((column) => column.header)
      ? `<thead><tr>${table.columns
          .map((column) => {
            const styles = [
              headerFill ? `background:#${headerFill}` : "background:transparent",
              `color:#${headerColor}`,
              `text-align:${safeTextAlign(column.align)}`,
              "font-weight:700",
              ...edges(filledHeader ? rule : `${Math.max(1.25, borderWidth * 2)}px solid #${borderColor}`),
            ];
            return `<th style="${escapeHtml(styles.join(";"))}">${escapeHtml(column.header ?? "")}</th>`;
          })
          .join("")}</tr></thead>`
      : "";
  const body = `<tbody>${table.rows
    .map((row, rowIndex) => {
      const last = rowIndex === table.rows.length - 1;
      return `<tr>${row
        .map((cell, columnIndex) => {
          const fill = cell.fill ?? (table.striped && rowIndex % 2 === 1 ? stripeFill : undefined);
          const styles = [
            `text-align:${safeTextAlign(cell.align ?? table.columns[columnIndex]?.align)}`,
            cell.bold ? "font-weight:700" : "",
            fill ? `background:#${safeHexColor(resolveStringToken(deck.theme, fill, stripeFill))}` : "",
            cell.color ? `color:#${safeHexColor(resolveStringToken(deck.theme, cell.color, foreground))}` : "",
            ...(borders === "rows" && last ? [] : edges(rule)),
          ]
            .filter(Boolean)
            .join(";");
          return `<td style="${escapeHtml(styles)}">${escapeHtml(cell.text)}</td>`;
        })
        .join("")}</tr>`;
    })
    .join("")}</tbody>`;
  return `<div class="node node-table" ${attributes(node, [...frame, ...surfaceDeclarations(node), "overflow:hidden"])}>${debug}<table data-native="table" data-font-size="${fontSize}" data-borders="${escapeHtml(borders)}"${headerFill ? ` data-header-fill="${headerFill}"` : ""} data-header-color="${headerColor}" data-border-color="${borderColor}" style="width:100%;height:100%;border-collapse:collapse;table-layout:fixed;font-family:${escapeHtml(JSON.stringify(deck.theme.fonts.sans))},Arial,sans-serif;font-size:${fontSize}px;line-height:1.35;color:#${foreground}">${colgroup}${header}${body}</table></div>`;
}

function chartPalette(node: LayoutNode): string[] {
  return (node.chart?.series ?? []).map((series) => safeHexColor(series.color ?? "176B68", "176B68"));
}

const DEFAULT_CATEGORY_PALETTE = ["176B68", "6657D9", "E99024", "3F6DE0", "D94B5B"];

/** Theme chart colors, in order. Pie and doughnut slices cycle through them, as in the PPTX export. */
export function themeChartPalette(deck: Pick<LayoutDeck, "theme">): string[] {
  const colors = deck.theme.colors;
  const palette = [colors.chart1, colors.chart2, colors.chart3, colors.chart4, colors.chart5]
    .filter((value): value is string => typeof value === "string" && value.length > 0)
    .map((value) => safeHexColor(value, "176B68"));
  return palette.length > 0 ? palette : DEFAULT_CATEGORY_PALETTE;
}

function sliceColors(node: LayoutNode, palette: readonly string[]): string[] {
  const base = (palette.length > 0 ? palette : DEFAULT_CATEGORY_PALETTE).map((value) => safeHexColor(value, "176B68"));
  return (node.chart?.categories ?? []).map((_, index) => base[index % base.length]!);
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
  const legendPos = safeLegendPosition(chart.legendPos);
  const titleHeight = chart.title ? 22 : 6;
  const showLegend = chart.showLegend !== false;
  const sideLegendWidth =
    showLegend && (legendPos === "l" || legendPos === "r") ? Math.min(112, Math.max(72, width * 0.24)) : 0;
  return {
    l: base.l + (showLegend && legendPos === "l" ? sideLegendWidth : 0),
    r: base.r + (showLegend && legendPos === "r" ? sideLegendWidth : 0),
    t: titleHeight + (showLegend && legendPos === "t" ? 20 : 0),
    b: base.b + (showLegend && legendPos === "b" ? 22 : 0),
    legendPos,
    sideLegendWidth,
  };
}

type Chart = NonNullable<LayoutNode["chart"]>;

function cartesianPlot(width: number, height: number, chart: Chart) {
  const pad = chartGeometry(width, chart, { l: 34, r: 8, b: 22 });
  const plotW = Math.max(1, width - pad.l - pad.r);
  const plotH = Math.max(1, height - pad.t - pad.b);
  const positive = chart.categories.map(() => 0);
  const negative = chart.categories.map(() => 0);
  let min = 0;
  let max = 0;
  const series = chart.series.map((item) =>
    item.values.map((value, index) => {
      const running = value < 0 ? negative : positive;
      const start = chart.stacked ? (running[index] ?? 0) : 0;
      const end = start + value;
      running[index] = end;
      min = Math.min(min, end);
      max = Math.max(max, end);
      return { start, end };
    }),
  );
  const step = niceStep((max - min) / 4);
  max = Math.ceil(max / step) * step;
  min = Math.floor(min / step) * step;
  const ticks: number[] = [];
  for (let value = min; value <= max + step / 2; value += step) ticks.push(Number(value.toPrecision(10)));
  const y = (value: number) => pad.t + (1 - (value - min) / (max - min || 1)) * plotH;
  const x = (index: number) => pad.l + (index * plotW) / Math.max(1, chart.categories.length - 1);
  return { pad, plotW, plotH, series, y, x, ticks };
}

/**
 * A bar rounded only at its free end; the end on the baseline stays square so bars sit flat on the axis.
 * Negative bars grow downward, so their free end is the bottom.
 */
function barPath(x: number, top: number, width: number, height: number, radius: number, downward: boolean): string {
  const r = Math.max(0, radius);
  const right = x + width;
  const bottom = top + height;
  const f = (value: number) => value.toFixed(2);
  if (r === 0) return `M ${f(x)} ${f(top)} H ${f(right)} V ${f(bottom)} H ${f(x)} Z`;
  return downward
    ? `M ${f(x)} ${f(top)} H ${f(right)} V ${f(bottom - r)} Q ${f(right)} ${f(bottom)} ${f(right - r)} ${f(bottom)} H ${f(x + r)} Q ${f(x)} ${f(bottom)} ${f(x)} ${f(bottom - r)} Z`
    : `M ${f(x)} ${f(bottom)} V ${f(top + r)} Q ${f(x)} ${f(top)} ${f(x + r)} ${f(top)} H ${f(right - r)} Q ${f(right)} ${f(top)} ${f(right)} ${f(top + r)} V ${f(bottom)} Z`;
}

/** A 1, 2 or 5 × 10ⁿ step, so gridlines land on round numbers. */
function niceStep(rough: number): number {
  if (!(rough > 0)) return 1;
  const magnitude = 10 ** Math.floor(Math.log10(rough));
  const fraction = rough / magnitude;
  return (fraction <= 1 ? 1 : fraction <= 2 ? 2 : fraction <= 5 ? 5 : 10) * magnitude;
}

function formatTick(value: number): string {
  const abs = Math.abs(value);
  if (abs >= 1_000_000) return `${Number((value / 1_000_000).toPrecision(3))}M`;
  if (abs >= 10_000) return `${Number((value / 1_000).toPrecision(3))}k`;
  return String(Number(value.toPrecision(6)));
}

/** Horizontal gridlines with their value labels, drawn under the marks. */
function gridLines(width: number, pad: ChartGeometry, ticks: readonly number[], y: (value: number) => number): string {
  return ticks
    .map((tick) => {
      const at = y(tick).toFixed(2);
      const opacity = tick === 0 ? 0.48 : 0.2;
      return `<rect class="chart-grid" x="${pad.l}" y="${Math.round(y(tick) - 0.5)}" width="${Math.max(0, width - pad.r - pad.l).toFixed(2)}" height="1" fill="currentColor" opacity="${opacity}"/><text x="${pad.l - 6}" y="${at}" dy="3.5" text-anchor="end" fill="currentColor" font-size="10">${formatTick(tick)}</text>`;
    })
    .join("");
}

function renderBarChart(width: number, height: number, node: LayoutNode): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = chartPalette(node);
  const { pad, plotW, plotH, series, y, ticks } = cartesianPlot(width, height, chart);
  const groupW = plotW / Math.max(1, chart.categories.length);
  const barsPerGroup = chart.stacked ? 1 : Math.max(1, chart.series.length);
  // Clustered bars keep a hairline gap between series; groups breathe at ~45% of their slot.
  const seriesGap = chart.stacked ? 0 : Math.min(4, groupW * 0.02, groupW / (4 * barsPerGroup));
  const barW = Math.min(44, (groupW * 0.55 - seriesGap * (barsPerGroup - 1)) / barsPerGroup);
  const clusterW = barW * barsPerGroup + seriesGap * (barsPerGroup - 1);
  const groupCenter = (index: number) => pad.l + (index + 0.5) * groupW;
  const bars = series.flatMap((points, seriesIndex) =>
    points.map(({ start, end }, index) => {
      const x = groupCenter(index) - clusterW / 2 + (chart.stacked ? 0 : seriesIndex * (barW + seriesGap));
      const top = Math.min(y(start), y(end));
      const barH = Math.abs(y(start) - y(end));
      const stack = chart.stacked ? ` data-stack-offset="${start}"` : "";
      const radius = chart.stacked ? 0 : Math.min(3, barW / 6, barH);
      if (radius === 0) {
        return `<rect class="chart-bar${chart.stacked ? " chart-bar-stacked" : ""}" data-series="${escapeHtml(chart.series[seriesIndex]?.name ?? "")}"${stack} x="${x.toFixed(2)}" y="${top.toFixed(2)}" width="${barW.toFixed(2)}" height="${barH.toFixed(2)}" fill="#${colors[seriesIndex] ?? "176B68"}"/>`;
      }
      return `<path class="chart-bar${chart.stacked ? " chart-bar-stacked" : ""}" data-series="${escapeHtml(chart.series[seriesIndex]?.name ?? "")}"${stack} d="${barPath(x, top, barW, barH, radius, end < start)}" fill="#${colors[seriesIndex] ?? "176B68"}"/>`;
    }),
  );
  const labels = categoryLabels(pad, plotH, node, groupCenter);
  return `${chartChrome(width, height, pad, chart, colors)}${gridLines(width, pad, ticks, y)}${bars.join("")}${labels}`;
}

function renderLineChart(width: number, height: number, node: LayoutNode): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = chartPalette(node);
  const { pad, plotH, series, x, y, ticks } = cartesianPlot(width, height, chart);
  const polylines = series.map((values, index) => {
    const color = colors[index] ?? "176B68";
    const points = values.map(({ end }, i) => `${x(i).toFixed(2)},${y(end).toFixed(2)}`).join(" ");
    const dots = values
      .map(
        ({ end }, i) =>
          `<circle cx="${x(i).toFixed(2)}" cy="${y(end).toFixed(2)}" r="3" fill="#${safeHexColor(color)}"/>`,
      )
      .join("");
    return `<polyline fill="none" stroke="#${safeHexColor(color)}" stroke-width="2.25" stroke-linejoin="round" stroke-linecap="round" points="${points}"/>${dots}`;
  });
  return `${chartChrome(width, height, pad, chart, colors)}${gridLines(width, pad, ticks, y)}${polylines.join("")}${categoryLabels(pad, plotH, node, x)}`;
}

function renderPieChart(width: number, height: number, node: LayoutNode, palette: readonly string[]): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = sliceColors(node, palette);
  const pad = chartGeometry(width, chart, { l: 12, r: 12, b: 8 });
  const cx = pad.l + (width - pad.l - pad.r) / 2;
  const cy = pad.t + (height - pad.t - pad.b) / 2;
  const radius = Math.max(12, Math.min(width - pad.l - pad.r, height - pad.t - pad.b) / 2 - 8);
  const values = chart.series[0]?.values ?? [];
  const total = values.reduce((sum, value) => sum + Math.max(0, value), 0) || 1;
  let angle = -Math.PI / 2;
  const slices = values.map((value, index) => {
    if (value > 0 && value === total) {
      return `<circle cx="${cx}" cy="${cy}" r="${radius}" fill="#${safeHexColor(colors[index] ?? colors[0] ?? "176B68", "176B68")}"/>`;
    }
    const slice = (Math.max(0, value) / total) * Math.PI * 2;
    const start = angle;
    angle += slice;
    const x1 = cx + Math.cos(start) * radius;
    const y1 = cy + Math.sin(start) * radius;
    const x2 = cx + Math.cos(angle) * radius;
    const y2 = cy + Math.sin(angle) * radius;
    const large = slice > Math.PI ? 1 : 0;
    const color = colors[index] ?? colors[0] ?? "176B68";
    return `<path d="M ${cx.toFixed(2)} ${cy.toFixed(2)} L ${x1.toFixed(2)} ${y1.toFixed(2)} A ${radius.toFixed(2)} ${radius.toFixed(2)} 0 ${large} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} Z" fill="#${safeHexColor(color)}"/>`;
  });
  return `${chartChrome(width, height, pad, chart, colors, chart.categories)}${slices.join("")}`;
}

function categoryLabels(pad: ChartGeometry, plotH: number, node: LayoutNode, xAt: (index: number) => number): string {
  const chart = node.chart;
  if (!chart) return "";
  return chart.categories
    .map(
      (category, index) =>
        `<text x="${xAt(index).toFixed(2)}" y="${(pad.t + plotH + 15).toFixed(2)}" text-anchor="middle" fill="currentColor" font-size="11">${escapeHtml(category)}</text>`,
    )
    .join("");
}

function renderAreaChart(width: number, height: number, node: LayoutNode): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = chartPalette(node);
  const { pad, plotH, series, x, y, ticks } = cartesianPlot(width, height, chart);
  const areas = series.map((values, index) => {
    const upper = values.map(({ end }, i) => `${x(i).toFixed(2)},${y(end).toFixed(2)}`);
    const lower = values.map(({ start }, i) => `${x(i).toFixed(2)},${y(start).toFixed(2)}`).reverse();
    const points = [...upper, ...lower].join(" ");
    const color = colors[index] ?? "176B68";
    return `<polygon class="chart-area" data-series="${escapeHtml(chart.series[index]?.name ?? "")}" points="${points}" fill="#${safeHexColor(color)}" fill-opacity="0.35" stroke="#${safeHexColor(color)}" stroke-width="2.25" stroke-linejoin="round"/>`;
  });
  return `${chartChrome(width, height, pad, chart, colors)}${gridLines(width, pad, ticks, y)}${areas.join("")}${categoryLabels(pad, plotH, node, x)}`;
}

function renderDoughnutChart(width: number, height: number, node: LayoutNode, palette: readonly string[]): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = sliceColors(node, palette);
  const pad = chartGeometry(width, chart, { l: 12, r: 12, b: 8 });
  const cx = pad.l + (width - pad.l - pad.r) / 2;
  const cy = pad.t + (height - pad.t - pad.b) / 2;
  const outer = Math.max(12, Math.min(width - pad.l - pad.r, height - pad.t - pad.b) / 2 - 8);
  const inner = outer * 0.55;
  const values = chart.series[0]?.values ?? [];
  const total = values.reduce((sum, value) => sum + Math.max(0, value), 0) || 1;
  let angle = -Math.PI / 2;
  const segments = values.map((value, index) => {
    if (value > 0 && value === total) {
      return `<circle class="chart-doughnut-segment" data-series="${escapeHtml(chart.series[0]?.name ?? "")}" cx="${cx}" cy="${cy}" r="${(outer + inner) / 2}" fill="none" stroke="#${safeHexColor(colors[index] ?? colors[0] ?? "176B68", "176B68")}" stroke-width="${outer - inner}"/>`;
    }
    const slice = (Math.max(0, value) / total) * Math.PI * 2;
    const start = angle;
    angle += slice;
    const x1 = cx + Math.cos(start) * outer;
    const y1 = cy + Math.sin(start) * outer;
    const x2 = cx + Math.cos(angle) * outer;
    const y2 = cy + Math.sin(angle) * outer;
    const x3 = cx + Math.cos(angle) * inner;
    const y3 = cy + Math.sin(angle) * inner;
    const x4 = cx + Math.cos(start) * inner;
    const y4 = cy + Math.sin(start) * inner;
    const large = slice > Math.PI ? 1 : 0;
    const color = colors[index] ?? colors[0] ?? "176B68";
    return `<path class="chart-doughnut-segment" data-series="${escapeHtml(chart.series[0]?.name ?? "")}" d="M ${x1.toFixed(2)} ${y1.toFixed(2)} A ${outer.toFixed(2)} ${outer.toFixed(2)} 0 ${large} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} L ${x3.toFixed(2)} ${y3.toFixed(2)} A ${inner.toFixed(2)} ${inner.toFixed(2)} 0 ${large} 0 ${x4.toFixed(2)} ${y4.toFixed(2)} Z" fill="#${safeHexColor(color)}"/>`;
  });
  return `${chartChrome(width, height, pad, chart, colors, chart.categories)}${segments.join("")}`;
}

function renderScatterChart(width: number, height: number, node: LayoutNode): string {
  const chart = node.chart;
  if (!chart) return "";
  const colors = chartPalette(node);
  const { pad, plotW, plotH, x, y, ticks } = cartesianPlot(width, height, chart);
  const xs = chart.xs ?? [];
  const min = xs.reduce((lowest, value) => Math.min(lowest, value), Infinity);
  const max = xs.reduce((highest, value) => Math.max(highest, value), -Infinity);
  const xValue = (value: number) => pad.l + (max === min ? 0.5 : (value - min) / (max - min)) * plotW;
  const dots = chart.series
    .flatMap((series, seriesIndex) =>
      series.values.map((value, index) => {
        const numericX = xs[index];
        const cx = numericX === undefined ? x(index) : xValue(numericX);
        return `<circle class="chart-scatter-dot" data-series="${escapeHtml(series.name)}" data-x="${numericX ?? index}" cx="${cx.toFixed(2)}" cy="${y(value).toFixed(2)}" r="4" fill="#${colors[seriesIndex] ?? "176B68"}"/>`;
      }),
    )
    .join("");
  const tickCount = max === min ? 1 : 5;
  const labels =
    xs.length > 0
      ? Array.from({ length: tickCount }, (_, index) => {
          const value = min + ((max - min) * index) / Math.max(1, tickCount - 1);
          const label = Number(value.toPrecision(8));
          return `<text class="chart-scatter-tick" data-value="${label}" x="${xValue(value).toFixed(2)}" y="${(pad.t + plotH + 14).toFixed(2)}" text-anchor="middle" fill="currentColor" font-size="11">${label}</text>`;
        }).join("")
      : categoryLabels(pad, plotH, node, x);
  return `${chartChrome(width, height, pad, chart, colors)}${gridLines(width, pad, ticks, y)}${dots}${labels}`;
}

function chartChrome(
  width: number,
  height: number,
  geometry: ChartGeometry,
  chart: NonNullable<LayoutNode["chart"]>,
  colors: readonly string[],
  labels: readonly string[] = chart.series.map((series) => series.name),
): string {
  const title = chart.title
    ? `<text x="${(width / 2).toFixed(2)}" y="14" text-anchor="middle" fill="currentColor" font-size="11" font-weight="700">${escapeHtml(chart.title)}</text>`
    : "";
  if (chart.showLegend === false) return title;
  const position = geometry.legendPos;
  const horizontal = position === "t" || position === "b";
  // Horizontal legends size each item to its label and center the row, like PowerPoint does.
  const fontSize = 11;
  const swatch = 8;
  const itemWidths = labels.map((label) => swatch + 6 + label.length * fontSize * 0.55);
  const rowWidth = itemWidths.reduce((sum, item) => sum + item, 0) + 18 * Math.max(0, labels.length - 1);
  let cursor = Math.max(4, (width - rowWidth) / 2);
  const items = labels.map((label, index) => {
    const x = horizontal ? cursor : position === "l" ? 6 : width - geometry.sideLegendWidth + 6;
    if (horizontal) cursor += itemWidths[index]! + 18;
    const y = horizontal ? (position === "t" ? (chart.title ? 24 : 4) : height - 13) : geometry.t + index * 18;
    return `<rect x="${x.toFixed(2)}" y="${y}" width="${swatch}" height="${swatch}" rx="${swatch / 2}" fill="#${safeHexColor(colors[index] ?? "176B68", "176B68")}"/><text x="${(x + swatch + 6).toFixed(2)}" y="${y + 8}" fill="currentColor" font-size="${fontSize}">${escapeHtml(label)}</text>`;
  });
  return `${title}<g class="chart-legend" data-legend-position="${escapeHtml(position)}">${items.join("")}</g>`;
}

/**
 * Standalone SVG for a laid-out chart node. Raster renderers share this markup
 * so the HTML preview and image previews cannot drift apart.
 */
export function renderChartSvg(
  node: LayoutNode,
  palette: readonly string[] = DEFAULT_CATEGORY_PALETTE,
  ink = "142231",
): string {
  if (!node.chart) return "";
  const width = Math.max(1, node.frame.width);
  const height = Math.max(1, node.frame.height);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" font-family="Arial, sans-serif" color="#${safeHexColor(ink)}">${chartPlot(width, height, node, palette)}</svg>`;
}

function chartPlot(width: number, height: number, node: LayoutNode, palette: readonly string[]): string {
  const chart = node.chart!;
  return chart.kind === "pie"
    ? renderPieChart(width, height, node, palette)
    : chart.kind === "doughnut"
      ? renderDoughnutChart(width, height, node, palette)
      : chart.kind === "line"
        ? renderLineChart(width, height, node)
        : chart.kind === "area"
          ? renderAreaChart(width, height, node)
          : chart.kind === "scatter"
            ? renderScatterChart(width, height, node)
            : renderBarChart(width, height, node);
}

function renderChart(
  node: LayoutNode,
  frame: readonly string[],
  debug: string,
  palette: readonly string[],
  ink: string,
): string {
  const chart = node.chart;
  if (!chart) return "";
  const width = Math.max(1, node.frame.width);
  const height = Math.max(1, node.frame.height);
  const seriesNames = chart.series.map((series) => series.name).join(",");
  const plot = chartPlot(width, height, node, palette);
  return `<div class="node node-chart" ${attributes(node, [...frame, ...surfaceDeclarations(node), "overflow:hidden"])}>${debug}<svg role="img" aria-label="${escapeHtml(chart.alt?.trim() || chartSummary(chart))}" color="#${safeHexColor(ink)}" data-native="chart" data-chart-kind="${escapeHtml(chart.kind)}" data-chart-series="${escapeHtml(seriesNames)}" data-chart-legend="${chart.showLegend === false ? "off" : safeLegendPosition(chart.legendPos)}" viewBox="0 0 ${width} ${height}" width="100%" height="100%" preserveAspectRatio="xMidYMid meet">${plot}</svg></div>`;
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
    ...(slide.section === undefined ? [] : [`data-slide-section="${escapeHtml(slide.section)}"`]),
    `data-slide-hidden="${slide.hidden ? "true" : "false"}"`,
    `data-has-notes="${slide.notes ? "true" : "false"}"`,
    `data-preview-fidelity="${reasons.length > 0 ? "native-approximate" : "preview-equivalent"}"`,
    ...(reasons.length === 0 ? [] : [`data-preview-approximations="${reasons.join(",")}"`]),
  ].join(" ");
}

export async function drawHtmlDocument(
  deck: LayoutDeck,
  options: Omit<RenderHtmlOptions, "outputPath">,
  imageSource: ImageResolver,
): Promise<string> {
  const diagnostics = options.diagnostics ?? [];
  deck = revealFrames(deck);
  const slides: string[] = [];

  for (let index = 0; index < deck.slides.length; index += 1) {
    const slide = deck.slides[index];
    if (!slide) continue;
    const nodes = await Promise.all(slide.nodes.map((node) => renderNode(node, deck, imageSource)));
    const flags = [slide.section ?? "", slide.hidden ? "Hidden" : "", slide.notes ? "Notes" : ""].filter(Boolean);
    slides.push(`
      <section class="slide-card${slide.hidden ? " slide-card-hidden" : ""}" id="preview-${escapeHtml(slide.id)}" ${slideFidelityAttributes(slide)} aria-label="${escapeHtml(`Slide ${index + 1}${slideAccessibility(slide).title ? `: ${slideAccessibility(slide).title}` : ""}`)}">
        <header><div><strong>${String(index + 1).padStart(2, "0")}</strong><span>${escapeHtml(slide.title ?? slide.id)}</span>${flags.length > 0 ? `<span class="slide-flags">${escapeHtml(flags.join(" · "))}</span>` : ""}</div>${diagnosticsForSlide(diagnostics, slide.id)}</header>
        <div class="slide-frame" style="--sw:${slide.size.width};--sh:${slide.size.height}"><div class="slide" style="width:${slide.size.width}px;height:${slide.size.height}px;background:#${safeHexColor(slide.background, "F7F8FA")}">${nodes.join("")}</div></div>
        ${slide.notes ? `<aside class="slide-notes" data-native="notes" hidden>${escapeHtml(slide.notes)}</aside>` : ""}
      </section>`);
  }

  const errorCount = diagnostics.filter((diagnostic) => diagnostic.severity === "error").length;
  const warningCount = diagnostics.filter((diagnostic) => diagnostic.severity === "warning").length;
  const health = errorCount > 0 ? `${errorCount} errors` : warningCount > 0 ? `${warningCount} warnings` : "clean";
  const html = `<!doctype html>
<html lang="${escapeHtml(deck.metadata.language)}">
<head>
<meta charset="utf-8"/>
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src 'self' data: https: http:; font-src 'self' data:; base-uri 'none'; form-action 'none'"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>${escapeHtml(deck.metadata.title ?? "PPTX UI Preview")}</title>
<style>
:root{color-scheme:dark;font-family:Inter,ui-sans-serif,system-ui,Arial,sans-serif;background:#0c121a;color:#edf4fa}
*{box-sizing:border-box}body{margin:0;background:radial-gradient(circle at 18% -10%,#1a2a3c 0,#0c121a 46%,#080c11 100%);min-height:100vh}
.toolbar{position:sticky;top:0;z-index:999;display:flex;align-items:center;justify-content:space-between;gap:16px;padding:16px 24px;background:#0c121af2;border-bottom:1px solid #ffffff14;backdrop-filter:blur(18px)}
.toolbar h1{font-size:15px;margin:0;letter-spacing:-.01em}.toolbar p{font-size:12px;color:#93a6b8;margin:4px 0 0}.debug-toggle-input{position:fixed;width:1px;height:1px;opacity:0;pointer-events:none}.debug-toggle-control{display:inline-flex;align-items:center;min-height:32px;background:#172536;border:1px solid #ffffff1f;color:#edf4fa;border-radius:999px;padding:8px 13px;cursor:pointer;font:12px/1 Inter,Arial,sans-serif}.debug-toggle-input:focus-visible~.toolbar .debug-toggle-control{outline:2px solid #7dd3fc;outline-offset:2px}
main{display:grid;grid-template-columns:minmax(0,1040px);gap:32px;padding:32px 24px 48px;justify-content:center}
.slide-card{width:min(100%,1040px)}.slide-card header{display:flex;justify-content:space-between;align-items:center;min-height:22px;margin:0 0 12px;color:#9cb0c1;font-size:12px}.slide-card header div{display:flex;gap:10px;align-items:center}.slide-card header strong{font-variant-numeric:tabular-nums;color:#dce8f3}
.slide-card-hidden .slide-frame{opacity:.76}.slide-flags{border:1px solid #ffffff26;border-radius:999px;padding:2px 7px;color:#d4bd8c;font-size:10px;text-transform:uppercase;letter-spacing:.06em}
.slide-frame{container-type:inline-size;width:100%;aspect-ratio:var(--sw)/var(--sh);position:relative;overflow:hidden;border-radius:14px;box-shadow:0 28px 80px #0007;border:1px solid #ffffff18}
.slide{position:absolute;top:0;left:0;overflow:hidden;transform-origin:top left;transform:scale(tan(atan2(100cqi, calc(var(--sw) * 1px))));transform:scale(calc(100cqi / (var(--sw) * 1px)))}
.node-text>span:first-child{width:100%}.rich-line{display:block;position:relative;white-space:pre}.rich-marker{position:absolute;top:0;text-align:left}.rich-line a{color:inherit}
.node-table table{width:100%;height:100%}.node-table th,.node-table td{padding:7px 12px;vertical-align:middle;overflow:hidden;text-overflow:ellipsis}.node-table th{letter-spacing:.02em}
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
  return html;
}
