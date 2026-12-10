import type { LayoutSnapshot, LayoutSnapshotNode } from "./layout-snapshot.js";
import type { Frame } from "./types.js";

/** One word a viewer drew, in that viewer's page coordinates (PDF points, top-left origin). */
export interface ObservedWord {
  readonly text: string;
  readonly xMin: number;
  readonly yMin: number;
  readonly xMax: number;
  readonly yMax: number;
}

export interface ObservedPage {
  readonly width: number;
  readonly height: number;
  readonly words: readonly ObservedWord[];
}

export type LineBreakStatus = "exact" | "same-line-count" | "different-line-count" | "not-found";

export interface LineBreakNodeResult {
  readonly slideId: string;
  readonly nodeId: string;
  readonly status: LineBreakStatus;
  readonly expected: readonly string[];
  readonly observed: readonly string[];
  /** Observed minus expected line count. */
  readonly lineCountDelta: number;
}

export interface LineBreakDriftReport {
  readonly format: "pptx-ui-line-break-drift/v1";
  readonly viewer: string;
  readonly deckId: string;
  readonly sourceRevision: string;
  readonly summary: {
    readonly textNodes: number;
    readonly compared: number;
    readonly exact: number;
    readonly sameLineCount: number;
    readonly differentLineCount: number;
    readonly notFound: number;
    readonly maxLineCountDelta: number;
    /** Share of compared text nodes whose breaks differ from layout, 0–1. */
    readonly driftRate: number;
  };
  readonly nodes: readonly LineBreakNodeResult[];
}

const ENTITIES: Readonly<Record<string, string>> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

function decodeEntities(value: string): string {
  return value.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/giu, (whole, entity: string) => {
    if (entity.startsWith("#x") || entity.startsWith("#X"))
      return String.fromCodePoint(Number.parseInt(entity.slice(2), 16));
    if (entity.startsWith("#")) return String.fromCodePoint(Number.parseInt(entity.slice(1), 10));
    return ENTITIES[entity.toLowerCase()] ?? whole;
  });
}

function attribute(tag: string, name: string): number {
  const match = new RegExp(`\\b${name}="([^"]*)"`, "u").exec(tag);
  const value = match ? Number.parseFloat(match[1] ?? "") : Number.NaN;
  if (!Number.isFinite(value)) throw new Error(`Missing numeric ${name} in ${tag.slice(0, 80)}.`);
  return value;
}

/** Parse the XHTML written by Poppler's `pdftotext -bbox-layout` (or `-bbox`). */
export function parsePdfTextLayout(xhtml: string): ObservedPage[] {
  const pages: ObservedPage[] = [];
  const pagePattern = /<page\b([^>]*)>([\s\S]*?)<\/page>/gu;
  for (const page of xhtml.matchAll(pagePattern)) {
    const head = `<page${page[1] ?? ""}>`;
    const words: ObservedWord[] = [];
    for (const word of (page[2] ?? "").matchAll(/<word\b([^>]*)>([\s\S]*?)<\/word>/gu)) {
      const tag = `<word${word[1] ?? ""}>`;
      const text = decodeEntities(word[2] ?? "").trim();
      if (!text) continue;
      words.push({
        text,
        xMin: attribute(tag, "xMin"),
        yMin: attribute(tag, "yMin"),
        xMax: attribute(tag, "xMax"),
        yMax: attribute(tag, "yMax"),
      });
    }
    pages.push({ width: attribute(head, "width"), height: attribute(head, "height"), words });
  }
  return pages;
}

interface TextTarget {
  readonly id: string;
  readonly frame: Frame;
  readonly lines: readonly string[];
  readonly depth: number;
}

function collectText(nodes: readonly LayoutSnapshotNode[], output: TextTarget[], depth = 0): void {
  for (const node of nodes) {
    if (node.text && node.text.value.trim()) {
      output.push({ id: node.id, frame: node.frame, lines: node.text.lines, depth });
    }
    collectText(node.children, output, depth + 1);
  }
}

function normalizeLine(line: string): string {
  return line.normalize("NFKC").replace(/\s+/gu, " ").trim();
}

function contains(frame: Frame, x: number, y: number, tolerance: number): boolean {
  return (
    x >= frame.x - tolerance &&
    x <= frame.x + frame.width + tolerance &&
    y >= frame.y - tolerance &&
    y <= frame.y + frame.height + tolerance
  );
}

/** Group words into visual lines by vertical center, then order each line left to right. */
function groupLines(words: readonly ObservedWord[]): string[] {
  const sorted = [...words].sort((a, b) => (a.yMin + a.yMax) / 2 - (b.yMin + b.yMax) / 2 || a.xMin - b.xMin);
  const lines: ObservedWord[][] = [];
  for (const word of sorted) {
    const center = (word.yMin + word.yMax) / 2;
    const current = lines.at(-1);
    const reference = current?.[0];
    if (
      current &&
      reference &&
      Math.abs(center - (reference.yMin + reference.yMax) / 2) <= (reference.yMax - reference.yMin) / 2
    ) {
      current.push(word);
    } else {
      lines.push([word]);
    }
  }
  return lines.map((line) =>
    line
      .sort((a, b) => a.xMin - b.xMin)
      .map((word) => word.text)
      .join(" "),
  );
}

export interface LineBreakDriftOptions {
  /** Label written into the report, for example `powerpoint-windows`. */
  readonly viewer?: string;
  /** Points of slack around each text frame when assigning words. Defaults to 2. */
  readonly tolerance?: number;
}

/**
 * Compare the line breaks layout computed for every text node with the lines a
 * viewer actually drew, read from that viewer's PDF export. Pages pair with
 * visible slides in order.
 */
export function measureLineBreakDrift(
  snapshot: LayoutSnapshot,
  pages: readonly ObservedPage[],
  options: LineBreakDriftOptions = {},
): LineBreakDriftReport {
  const tolerance = options.tolerance ?? 2;
  const results: LineBreakNodeResult[] = [];
  let textNodes = 0;
  snapshot.slides.forEach((slide, index) => {
    const targets: TextTarget[] = [];
    collectText(slide.nodes, targets);
    textNodes += targets.length;
    const page = pages[index];
    const assigned = new Map<string, ObservedWord[]>();
    if (page) {
      const scaleX = snapshot.size.width / page.width;
      const scaleY = snapshot.size.height / page.height;
      for (const word of page.words) {
        const scaled: ObservedWord = {
          text: word.text,
          xMin: word.xMin * scaleX,
          xMax: word.xMax * scaleX,
          yMin: word.yMin * scaleY,
          yMax: word.yMax * scaleY,
        };
        const cx = (scaled.xMin + scaled.xMax) / 2;
        const cy = (scaled.yMin + scaled.yMax) / 2;
        // The deepest, then smallest, frame owns a word drawn inside nested text.
        const owner =
          targets
            .filter((target) => contains(target.frame, cx, cy, tolerance))
            .sort((a, b) => b.depth - a.depth || a.frame.width * a.frame.height - b.frame.width * b.frame.height)[0] ??
          // A viewer that wraps more lines than layout draws them below the
          // frame. Give such a word to the nearest frame directly above it.
          targets
            .filter(
              (target) =>
                cx >= target.frame.x - tolerance &&
                cx <= target.frame.x + target.frame.width + tolerance &&
                cy > target.frame.y + target.frame.height,
            )
            .sort((a, b) => b.frame.y + b.frame.height - (a.frame.y + a.frame.height))[0];
        if (!owner) continue;
        const list = assigned.get(owner.id) ?? [];
        list.push(scaled);
        assigned.set(owner.id, list);
      }
    }
    for (const target of targets) {
      const expected = target.lines.map(normalizeLine).filter((line) => line.length > 0);
      const words = assigned.get(target.id);
      const observed = words ? groupLines(words).map(normalizeLine) : [];
      const status: LineBreakStatus =
        observed.length === 0
          ? "not-found"
          : observed.length !== expected.length
            ? "different-line-count"
            : observed.every((line, lineIndex) => line === expected[lineIndex])
              ? "exact"
              : "same-line-count";
      results.push({
        slideId: slide.id,
        nodeId: target.id,
        status,
        expected,
        observed,
        lineCountDelta: observed.length - expected.length,
      });
    }
  });
  const count = (status: LineBreakStatus) => results.filter((result) => result.status === status).length;
  const compared = results.length - count("not-found");
  const exact = count("exact");
  return {
    format: "pptx-ui-line-break-drift/v1",
    viewer: options.viewer ?? "unknown",
    deckId: snapshot.deckId,
    sourceRevision: snapshot.sourceRevision,
    summary: {
      textNodes,
      compared,
      exact,
      sameLineCount: count("same-line-count"),
      differentLineCount: count("different-line-count"),
      notFound: count("not-found"),
      maxLineCountDelta: results.reduce(
        (maximum, result) =>
          result.status === "not-found" ? maximum : Math.max(maximum, Math.abs(result.lineCountDelta)),
        0,
      ),
      driftRate: compared === 0 ? 0 : (compared - exact) / compared,
    },
    nodes: results,
  };
}
