import { colorContrastRatio, compositeHexColor } from "./color.js";
import { DiagnosticCollector, pascalType } from "./diagnostics.js";
import { tableColumnWidths } from "./table-geometry.js";
import { exportFontFamily, fontAvailableIn, profileViewers } from "./fonts.js";
import { readingOrderConflicts, slideAccessibility } from "./accessibility.js";
import type { Diagnostic, Frame, ImageFit, LayoutDeck, LayoutNode, ShapeKind } from "./types.js";

/**
 * Decoded pixels for an `Image` node, keyed by node ID, used to check text
 * contrast over photographs. RGBA, row-major, 8 bits per channel. A small
 * thumbnail is enough: lint samples it, it never renders it.
 */
export interface ImagePixels {
  readonly width: number;
  readonly height: number;
  readonly data: Uint8Array | Uint8ClampedArray;
}

function outside(inner: Frame, outer: Frame, tolerance = 0.5): boolean {
  return (
    inner.x < outer.x - tolerance ||
    inner.y < outer.y - tolerance ||
    inner.x + inner.width > outer.x + outer.width + tolerance ||
    inner.y + inner.height > outer.y + outer.height + tolerance
  );
}

function intersects(a: Frame, b: Frame, tolerance = 0.5): boolean {
  return !(
    a.x + a.width <= b.x + tolerance ||
    b.x + b.width <= a.x + tolerance ||
    a.y + a.height <= b.y + tolerance ||
    b.y + b.height <= a.y + tolerance
  );
}

function paintedBounds(node: LayoutNode): Frame {
  const { x, y, width, height } = node.frame;
  const angle = ((node.style.rotate ?? 0) * Math.PI) / 180;
  const scaledWidth = Math.abs(Math.cos(angle) * width) + Math.abs(Math.sin(angle) * height);
  const scaledHeight = Math.abs(Math.sin(angle) * width) + Math.abs(Math.cos(angle) * height);
  return {
    x: x + (width - scaledWidth) / 2,
    y: y + (height - scaledHeight) / 2,
    width: scaledWidth,
    height: scaledHeight,
  };
}

function walk(
  nodes: readonly LayoutNode[],
  visitor: (node: LayoutNode, parent?: LayoutNode) => void,
  parent?: LayoutNode,
): void {
  for (const node of nodes) {
    visitor(node, parent);
    walk(node.children, visitor, node);
  }
}

interface Point {
  readonly x: number;
  readonly y: number;
}

interface PaintLayer {
  readonly frame: Frame;
  readonly opacity: number;
  readonly color?: string;
  readonly unknown?: boolean;
  readonly image?: { readonly nodeId: string; readonly fit: ImageFit };
  readonly shape?: ShapeKind | "rect";
}

/** The image's pixel under a slide point, honoring `fit`, or undefined where the image does not paint. */
function imagePixelAt(
  pixels: ImagePixels,
  frame: Frame,
  fit: ImageFit,
  point: Point,
): { readonly color: string; readonly alpha: number } | undefined {
  if (pixels.width <= 0 || pixels.height <= 0 || frame.width <= 0 || frame.height <= 0) return undefined;
  let drawn = frame;
  if (fit !== "fill") {
    const scale =
      fit === "contain"
        ? Math.min(frame.width / pixels.width, frame.height / pixels.height)
        : Math.max(frame.width / pixels.width, frame.height / pixels.height);
    const width = pixels.width * scale;
    const height = pixels.height * scale;
    drawn = { x: frame.x + (frame.width - width) / 2, y: frame.y + (frame.height - height) / 2, width, height };
  }
  if (point.x < drawn.x || point.y < drawn.y || point.x > drawn.x + drawn.width || point.y > drawn.y + drawn.height)
    return undefined;
  const column = Math.min(pixels.width - 1, Math.floor(((point.x - drawn.x) / drawn.width) * pixels.width));
  const row = Math.min(pixels.height - 1, Math.floor(((point.y - drawn.y) / drawn.height) * pixels.height));
  const offset = (row * pixels.width + column) * 4;
  const hex = (value: number | undefined) => (value ?? 0).toString(16).padStart(2, "0");
  return {
    color: `${hex(pixels.data[offset])}${hex(pixels.data[offset + 1])}${hex(pixels.data[offset + 2])}`.toUpperCase(),
    alpha: (pixels.data[offset + 3] ?? 255) / 255,
  };
}

function containsPoint(layer: PaintLayer, point: Point): boolean {
  const { frame } = layer;
  if (point.x < frame.x || point.x > frame.x + frame.width || point.y < frame.y || point.y > frame.y + frame.height)
    return false;

  if (layer.shape === "ellipse" && frame.width > 0 && frame.height > 0) {
    const dx = (point.x - (frame.x + frame.width / 2)) / (frame.width / 2);
    const dy = (point.y - (frame.y + frame.height / 2)) / (frame.height / 2);
    return dx * dx + dy * dy <= 1;
  }
  if (layer.shape === "diamond" && frame.width > 0 && frame.height > 0) {
    const dx = Math.abs(point.x - (frame.x + frame.width / 2)) / (frame.width / 2);
    const dy = Math.abs(point.y - (frame.y + frame.height / 2)) / (frame.height / 2);
    return dx + dy <= 1;
  }
  return true;
}

function textSamplePoints(frame: Frame): readonly Point[] {
  const centerX = frame.x + frame.width / 2;
  const centerY = frame.y + frame.height / 2;
  const quarterX = frame.width / 4;
  const quarterY = frame.height / 4;
  return [
    { x: centerX, y: centerY },
    { x: centerX - quarterX, y: centerY },
    { x: centerX + quarterX, y: centerY },
    { x: centerX, y: centerY - quarterY },
    { x: centerX, y: centerY + quarterY },
  ];
}

function backgroundAtPoint(
  slideBackground: string,
  layers: readonly PaintLayer[],
  point: Point,
  imagePixels?: ReadonlyMap<string, ImagePixels>,
): { readonly color: string; readonly reliable: boolean; readonly overImage: boolean } {
  let color = slideBackground;
  let reliable = true;
  let overImage = false;
  for (const layer of layers) {
    if (!containsPoint(layer, point) || layer.opacity <= 0) continue;
    if (layer.image) {
      const pixels = imagePixels?.get(layer.image.nodeId);
      if (!pixels) {
        overImage = true;
        reliable = false;
        continue;
      }
      const pixel = imagePixelAt(pixels, layer.frame, layer.image.fit, point);
      if (!pixel) continue;
      overImage = true;
      const alpha = layer.opacity * pixel.alpha;
      color = compositeHexColor(pixel.color, color, alpha);
      if (alpha >= 0.999) reliable = true;
      continue;
    }
    if (layer.unknown || !layer.color) {
      reliable = false;
      continue;
    }
    color = compositeHexColor(layer.color, color, layer.opacity);
    if (layer.opacity >= 0.999) reliable = true;
  }
  return { color, reliable, overImage };
}

function appendPaintLayers(layers: PaintLayer[], node: LayoutNode): void {
  const opacity = node.style.opacity ?? 1;
  if (node.style.backgroundColor) {
    layers.push({
      frame: node.frame,
      color: node.style.backgroundColor,
      opacity: opacity * (node.style.backgroundOpacity ?? 1),
      shape: node.style.borderRadius && node.style.borderRadius > 0 ? "roundRect" : "rect",
    });
  }
  if (node.shape?.fill) {
    layers.push({
      frame: node.frame,
      color: node.shape.fill,
      opacity: opacity * (node.style.backgroundOpacity ?? 1),
      shape: node.shape.kind,
    });
  }
  if (node.image) {
    layers.push({ frame: node.frame, opacity, image: { nodeId: node.id, fit: node.image.fit }, shape: "rect" });
  }
}

function visitInPaintOrder(
  nodes: readonly LayoutNode[],
  layers: PaintLayer[],
  visitor: (node: LayoutNode, layers: readonly PaintLayer[]) => void,
): void {
  for (const node of nodes) {
    appendPaintLayers(layers, node);
    visitor(node, layers);
    visitInPaintOrder(node.children, layers, visitor);
  }
}

function locate(slide: LayoutDeck["slides"][number], node: LayoutNode) {
  return {
    slideId: slide.id,
    nodeId: node.id,
    element: pascalType(node.type),
    ...(node.source === undefined ? {} : { source: node.source }),
  };
}

const IMAGE_SAMPLE_COLUMNS = 9;
const IMAGE_SAMPLE_ROWS = 5;

function imageSamplePoints(frame: Frame): readonly Point[] {
  const points: Point[] = [];
  for (let row = 0; row < IMAGE_SAMPLE_ROWS; row += 1) {
    for (let column = 0; column < IMAGE_SAMPLE_COLUMNS; column += 1) {
      points.push({
        x: frame.x + ((column + 0.5) / IMAGE_SAMPLE_COLUMNS) * frame.width,
        y: frame.y + ((row + 0.5) / IMAGE_SAMPLE_ROWS) * frame.height,
      });
    }
  }
  return points;
}

/**
 * Report low text contrast. Without `imagePixels`, text over an image is
 * skipped. With them, only text over an image is checked (`overImagesOnly`),
 * against a grid of the image's own pixels.
 */
function checkTextContrast(
  slide: LayoutDeck["slides"][number],
  diagnostics: DiagnosticCollector,
  options: { readonly imagePixels?: ReadonlyMap<string, ImagePixels>; readonly overImagesOnly?: boolean },
): void {
  const layers: PaintLayer[] = [];
  visitInPaintOrder(slide.nodes, layers, (node, currentLayers) => {
    if (!node.text) return;
    const underImage = currentLayers.some((layer) => layer.image && intersects(layer.frame, node.frame));
    if (options.overImagesOnly && !underImage) return;
    const points = underImage && options.imagePixels ? imageSamplePoints(node.frame) : textSamplePoints(node.frame);
    const backgrounds = points.map((point) =>
      backgroundAtPoint(slide.background, currentLayers, point, options.imagePixels),
    );
    if (backgrounds.some((background) => !background.reliable)) {
      if (options.overImagesOnly && backgrounds.some((background) => background.overImage)) {
        diagnostics.info(
          "a11y/contrast-unchecked",
          "Text sits over an image whose pixels could not be read, so its contrast was not checked.",
          { ...locate(slide, node), frame: node.frame },
        );
      }
      return;
    }

    // Rich text is as readable as its least readable run.
    const paints = node.text.paragraphs
      ? node.text.paragraphs.flatMap((paragraph) =>
          paragraph.runs
            .filter((run) => run.text.trim().length > 0)
            .map((run) => ({ color: run.color, alpha: run.colorOpacity ?? 1 })),
        )
      : [{ color: node.text.color, alpha: node.text.colorOpacity ?? 1 }];
    if (paints.length === 0) paints.push({ color: node.text.color, alpha: node.text.colorOpacity ?? 1 });
    const ratios = backgrounds.flatMap((background) =>
      paints.map((paint) => {
        const opacity = (node.style.opacity ?? 1) * paint.alpha;
        const foreground = opacity >= 0.999 ? paint.color : compositeHexColor(paint.color, background.color, opacity);
        return colorContrastRatio(foreground, background.color);
      }),
    );
    const ratio = Math.min(...ratios);
    // WCAG's large-text boundary is 18pt regular or 14pt bold. PPTX UI
    // geometry and font sizes are point-based, so no px conversion is needed.
    const large = node.text.fontSize >= 18 || (node.text.fontSize >= 14 && node.text.fontWeight >= 700);
    const minimum = large ? 3 : 4.5;
    if (ratio + 0.01 < minimum) {
      diagnostics.warning(
        "a11y/low-contrast",
        underImage
          ? `Text contrast over the image drops to ${ratio.toFixed(2)}:1; expected at least ${minimum.toFixed(1)}:1.`
          : `Text contrast is ${ratio.toFixed(2)}:1; expected at least ${minimum.toFixed(1)}:1.`,
        {
          ...locate(slide, node),
          frame: node.frame,
          suggestion: underImage
            ? "Put the text on a solid or translucent surface (for example bg-background/80), or move it to a calmer part of the image."
            : "Use a paired semantic foreground token or a readable *Ink token for text on neutral surfaces.",
        },
      );
    }
  });
}

/**
 * Contrast diagnostics for text that sits over `Image` nodes, sampled from
 * decoded pixels. `lintDeck` skips this text because the core has no image
 * decoder; renderers that can decode images call this afterwards.
 */
export function lintImageContrast(deck: LayoutDeck, imagePixels: ReadonlyMap<string, ImagePixels>): Diagnostic[] {
  const diagnostics = new DiagnosticCollector();
  for (const slide of deck.slides) checkTextContrast(slide, diagnostics, { imagePixels, overImagesOnly: true });
  return diagnostics.items;
}

export function lintDeck(deck: LayoutDeck): Diagnostic[] {
  const diagnostics = new DiagnosticCollector();
  // Google Slides imports a native PowerPoint chart as a picture (recorded in
  // docs/VIEWER_VALIDATION.md), so its data stops being editable there.
  const targetsGoogleSlides = profileViewers(deck.compatibility).includes("google-slides");
  const usedFonts = new Map<string, ReturnType<typeof locate>>();
  for (const slide of deck.slides) {
    const slideFrame: Frame = { x: 0, y: 0, width: slide.size.width, height: slide.size.height };
    const seenMissingFonts = new Set<string>();
    const seenSubstitutedFonts = new Set<string>();
    walk(slide.nodes, (node, parent) => {
      if (outside(node.frame, slideFrame) && node.style.allowOutside !== true) {
        diagnostics.error("layout/out-of-bounds", "Element extends outside the slide canvas.", {
          ...locate(slide, node),
          frame: node.frame,
          suggestion: "Reduce its size, move it inward, or use an overflow-aware layout component.",
        });
      }
      if (node.frame.width < 0 || node.frame.height < 0) {
        diagnostics.error("layout/negative-size", "Element has a negative computed size.", {
          ...locate(slide, node),
          frame: node.frame,
        });
      }
      if (node.table) {
        const fixedWidth = node.table.columns.reduce((sum, column) => sum + (column.width ?? 0), 0);
        if (fixedWidth > node.frame.width + 0.5) {
          diagnostics.error(
            "table/columns-too-wide",
            `Table columns total ${fixedWidth}pt but the table frame is only ${node.frame.width.toFixed(1)}pt wide.`,
            {
              ...locate(slide, node),
              frame: node.frame,
              suggestion: "Omit column widths for equal columns, or fit the widths within the table frame.",
            },
          );
        }
        // A native table cell clips text that cannot wrap, so flag a column
        // narrower than its longest word (an average-glyph estimate) plus the
        // 12 pt cell insets on each side.
        const table = node.table;
        const fontSize = table.fontSize ?? 12;
        const columnCount = Math.max(table.columns.length, ...table.rows.map((row) => row.length));
        const widths = tableColumnWidths(table.columns, columnCount, node.frame.width);
        widths.forEach((width, index) => {
          const texts = [
            table.header ? (table.columns[index]?.header ?? "") : "",
            ...table.rows.map((row) => row[index]?.text ?? ""),
          ];
          const longestWord = Math.max(0, ...texts.flatMap((text) => text.split(/\s+/u)).map((word) => word.length));
          const needed = longestWord * fontSize * 0.5 + 24;
          if (longestWord > 0 && width < needed) {
            diagnostics.warning(
              "table/column-too-narrow",
              `Column ${index + 1} is ${width.toFixed(1)}pt wide; its longest word needs about ${needed.toFixed(0)}pt at ${fontSize}pt.`,
              {
                ...locate(slide, node),
                frame: node.frame,
                suggestion:
                  "Column widths are in points. Widen this column, omit its width so it shares the remaining space, or shorten the text.",
              },
            );
          }
        });
      }
      if (node.text?.overflowed) {
        diagnostics.error("text/overflow", `Text does not fit at ${node.text.fontSize.toFixed(1)}pt.`, {
          ...locate(slide, node),
          frame: node.frame,
          suggestion:
            "Shorten the copy, increase the box, choose a different slide pattern, or allow controlled shrinking.",
        });
      }
      const requestedFont = node.text?.fontFamilyRequested ?? node.text?.fontFamily;
      if (node.text && requestedFont) usedFonts.set(requestedFont, usedFonts.get(requestedFont) ?? locate(slide, node));
      const usedFont = node.text?.fontFamilyUsed ?? node.text?.fontFamily;
      const registration = deck.fonts?.find((entry) => entry.family === requestedFont);
      if (
        node.text?.fontSubstituted &&
        requestedFont &&
        registration?.fallback !== undefined &&
        !seenSubstitutedFonts.has(requestedFont)
      ) {
        seenSubstitutedFonts.add(requestedFont);
        diagnostics.info(
          "font/fallback",
          `Font "${requestedFont}" is not installed here; measured with its declared fallback "${usedFont}".`,
          {
            ...locate(slide, node),
            suggestion: `Register "${requestedFont}" files on <Deck fonts> for exact line breaks.`,
          },
        );
      } else if (node.text?.fontMissing && requestedFont && !seenMissingFonts.has(requestedFont)) {
        seenMissingFonts.add(requestedFont);
        diagnostics.warning(
          "font/missing",
          `Font "${requestedFont}" is not available and was substituted with "${usedFont}".`,
          {
            ...locate(slide, node),
            suggestion: `Register "${requestedFont}" on <Deck fonts> with files or a fallback, or choose an installed family.`,
          },
        );
      } else if (
        node.text?.fontSubstituted &&
        requestedFont &&
        usedFont !== undefined &&
        exportFontFamily(usedFont) !== requestedFont &&
        !seenSubstitutedFonts.has(requestedFont)
      ) {
        seenSubstitutedFonts.add(requestedFont);
        diagnostics.warning("font/substituted", `Font "${requestedFont}" was substituted with "${usedFont}".`, {
          ...locate(slide, node),
          suggestion: `Use "${usedFont}" explicitly if the substitution is intended.`,
        });
      }
      if (node.text) {
        const threshold =
          node.role === "display"
            ? 22
            : node.role === "title"
              ? 20
              : node.role === "heading"
                ? 14
                : node.role === "body"
                  ? 11
                  : node.role === "mono" || node.role === "caption" || node.role === "label"
                    ? 8
                    : 11;
        if (node.text.fontSize < threshold) {
          diagnostics.warning(
            "text/small-font",
            `Text is only ${node.text.fontSize.toFixed(1)}pt for role ${node.role ?? "text"}.`,
            {
              ...locate(slide, node),
              frame: node.frame,
              suggestion: `Keep ${node.role ?? "text"} at ${threshold}pt or larger, or choose a less dense pattern.`,
            },
          );
        }
      }
      if (node.type === "image" && node.image?.decorative !== true && !node.image?.alt.trim()) {
        diagnostics.warning("a11y/missing-alt", "Image is missing useful alternative text.", {
          ...locate(slide, node),
          suggestion: "Describe what the image shows in alt, or mark it decorative.",
        });
      }
      if (node.image && /^http:\/\//iu.test(node.image.src)) {
        diagnostics.error("asset/insecure-image-url", "Remote images are only fetched over https.", {
          ...locate(slide, node),
          suggestion: "Use the https: URL, or download the image into the project.",
        });
      } else if (node.image && /^https:\/\//iu.test(node.image.src) && node.image.integrity === undefined) {
        diagnostics.info(
          "asset/remote-image-unpinned",
          "This remote image can change after the deck is committed, so rebuilds may differ.",
          {
            ...locate(slide, node),
            suggestion:
              'Add integrity="sha256-…" (the build error prints the digest), or download the image into the project.',
          },
        );
      }
      if (node.type === "chart" && node.chart && !node.chart.alt?.trim() && !node.chart.title?.trim()) {
        diagnostics.info("a11y/chart-summary", "Chart has no alt or title; its alt text is generated from the data.", {
          ...locate(slide, node),
          suggestion: "Set alt to the chart's takeaway, for example which series grew fastest.",
        });
      }
      if (node.type === "chart" && targetsGoogleSlides) {
        diagnostics.info(
          "chart/image-in-google-slides",
          `Google Slides imports this chart as a picture; its data will not be editable there (${deck.compatibility} profile).`,
          {
            ...locate(slide, node),
            suggestion:
              "If people will edit the numbers in Google Slides, put them in a native Table next to the chart. Use the native or powerpoint-safe profile for PowerPoint-only decks.",
          },
        );
      }
      if (
        parent &&
        outside(node.frame, parent.frame, 1.25) &&
        parent.style.allowOverlap !== true &&
        node.style.allowOutside !== true
      ) {
        diagnostics.warning("layout/parent-overflow", "Child extends outside its parent frame.", {
          ...locate(slide, node),
          frame: node.frame,
        });
      }
      if (node.connector?.unresolved === true) {
        diagnostics.error("CONN002", `Connector "${node.id}" has an unresolvable endpoint; it will not render.`, {
          ...locate(slide, node),
        });
      }
    });

    checkTextContrast(slide, diagnostics, {});

    function checkSiblings(nodes: readonly LayoutNode[], parent?: LayoutNode) {
      if (!parent?.style.allowOverlap) {
        const checked = nodes
          .filter((node) => !node.style.allowOverlap && !node.style.allowOutside && node.type !== "connector")
          .map((node) => ({ node, bounds: paintedBounds(node) }));
        for (const [index, a] of checked.entries()) {
          for (const b of checked.slice(index + 1)) {
            if (intersects(a.bounds, b.bounds)) {
              diagnostics.warning(
                parent === undefined ? "layout/top-level-overlap" : "layout/child-overlap",
                `Elements "${a.node.id}" and "${b.node.id}" overlap.`,
                {
                  ...locate(slide, b.node),
                  frame: b.bounds,
                  suggestion: "Use a shared flex container or set allowOverlap on the region that owns the overlap.",
                },
              );
            }
          }
        }
      }
      for (const child of nodes) checkSiblings(child.children, child);
    }
    checkSiblings(slide.nodes);

    if (!slide.hidden) {
      if (slideAccessibility(slide).titleSource === "missing") {
        diagnostics.warning("a11y/missing-slide-title", "Slide has no title for screen readers.", {
          slideId: slide.id,
          ...(slide.source === undefined ? {} : { source: slide.source }),
          suggestion: 'Give a text node role="title", or set <Slide title> to add an off-slide title.',
        });
      }
      for (const { first, later } of readingOrderConflicts(slide)) {
        diagnostics.warning(
          "a11y/reading-order",
          `"${later.id}" sits above "${first.id}" but is read after it; screen readers follow paint order.`,
          {
            ...locate(slide, later),
            frame: later.frame,
            suggestion: `Move "${later.id}" before "${first.id}" in source, or position it with layout instead of zIndex.`,
          },
        );
      }
    }
  }

  const viewers = profileViewers(deck.compatibility);
  for (const [family, location] of usedFonts) {
    const missingIn = viewers.filter((viewer) => !fontAvailableIn(family, viewer, deck.fonts));
    if (missingIn.length === 0) continue;
    diagnostics.warning(
      "font/unavailable-in-viewer",
      `Font "${family}" is not known to be installed in ${missingIn.join(", ")}; the ${deck.compatibility} profile targets ${viewers.join(", ")}.`,
      {
        ...location,
        suggestion: `Choose a family those viewers ship, or declare availableIn on its <Deck fonts> registration if you distribute it.`,
      },
    );
  }
  return diagnostics.items;
}
