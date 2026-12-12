import type { ComputedLine, TextMeasureRequest, TextMeasureResult, TextMeasurer } from "@pptx-ui/core";
import { DEFAULT_FONT_ALIASES, resolveFontFamily } from "./fonts.js";
import {
  ellipsize,
  ellipsizeRange,
  richRangeMeasurer,
  wrapRichParagraph,
  wrapText,
  type FontMeasureStyle,
  type RichLineRange,
  type RichRun,
  type WidthMeasure,
} from "./wrap.js";

const GEOMETRY_EPSILON = 0.5;

export abstract class BaseTextMeasurer implements TextMeasurer {
  abstract readonly name: string;
  protected abstract readonly measureWidth: WidthMeasure;
  protected readonly fontAliases: Readonly<Record<string, string>>;

  protected constructor(fontAliases: Readonly<Record<string, string>> = {}) {
    this.fontAliases = fontAliases;
  }

  protected resolveFont(family: string) {
    return resolveFontFamily(family, { ...DEFAULT_FONT_ALIASES, ...this.fontAliases });
  }

  measure(request: TextMeasureRequest): TextMeasureResult {
    if (request.paragraphs !== undefined && request.paragraphs.length > 0) return this.measureRich(request);
    const startingSize = request.style.fontSize;
    const minimumSize = Math.min(startingSize, request.style.minFontSize);
    const width = request.width ?? Number.POSITIVE_INFINITY;

    const resolvedFont = this.resolveFont(request.style.fontFamily);
    const atSize = (fontSize: number) => {
      const style: FontMeasureStyle = {
        fontFamily: resolvedFont.used,
        fontSize,
        fontWeight: request.style.fontWeight,
        italic: request.style.italic,
        letterSpacing: request.style.letterSpacing,
        horizontalSafety: request.style.horizontalSafety,
      };
      const lines = wrapText(request.text, width, style, this.measureWidth, request.textWrap);
      const lineHeight = fontSize * request.style.lineHeight;
      const naturalHeight = lines.length * lineHeight * request.style.verticalSafety;
      const naturalWidth = lines.reduce((maximum, line) => Math.max(maximum, this.measureWidth(line, style)), 0);
      const maxLines = request.maxLines ?? Number.POSITIVE_INFINITY;
      const lineFits = lines.length <= maxLines;
      const emptyWidth = request.width !== undefined && request.width <= 0 && request.text.length > 0;
      const heightFits = request.height === undefined || naturalHeight <= request.height + GEOMETRY_EPSILON;
      const widthFits =
        request.width === undefined || request.width <= 0
          ? !emptyWidth
          : naturalWidth <= request.width + GEOMETRY_EPSILON;
      const fits = lineFits && heightFits && widthFits;
      return { style, lines, naturalHeight, naturalWidth, maxLines, fits };
    };

    let measured = atSize(startingSize);
    let chosenSize = startingSize;

    if (!measured.fits && request.style.overflow === "shrink" && startingSize > minimumSize) {
      let low = minimumSize;
      let high = startingSize;
      let best = atSize(minimumSize);
      for (let iteration = 0; best.fits && iteration < 10 && high - low >= 0.25; iteration += 1) {
        const candidateSize = Math.floor(((low + high) / 2) * 4) / 4;
        if (candidateSize <= low) break;
        const candidate = atSize(candidateSize);
        if (candidate.fits) {
          best = candidate;
          low = candidateSize;
        } else {
          high = candidateSize;
        }
      }
      measured = best;
      chosenSize = measured.style.fontSize;
    }

    let lines = measured.lines;
    let truncated = false;
    let overflowed = !measured.fits;
    let overflowHandled = false;
    const lineHeight = chosenSize * request.style.lineHeight;
    const lineBoxHeight = lineHeight * request.style.verticalSafety;
    const heightLimit =
      request.height === undefined || request.height === Number.POSITIVE_INFINITY
        ? Number.POSITIVE_INFINITY
        : Number.isFinite(request.height) && Number.isFinite(lineBoxHeight) && lineBoxHeight > 0
          ? Math.max(0, Math.floor((request.height + GEOMETRY_EPSILON) / lineBoxHeight))
          : 0;
    const authoredLimit = Number.isFinite(measured.maxLines)
      ? Math.max(0, Math.floor(measured.maxLines))
      : Number.POSITIVE_INFINITY;
    const effectiveLimit = Math.min(authoredLimit, heightLimit);

    if (!measured.fits && request.style.overflow === "truncate") {
      const limit = Number.isFinite(effectiveLimit) ? Math.max(1, effectiveLimit) : lines.length;
      lines = lines.slice(0, limit);
      if (effectiveLimit >= 1) {
        const last = lines.at(-1) ?? "";
        lines[lines.length - 1] = ellipsize(last, width, measured.style, this.measureWidth);
        truncated = true;
      } else {
        truncated = lines.length < measured.lines.length;
      }
      overflowHandled = true;
    } else if (!measured.fits && request.style.overflow === "clip") {
      const limit = Number.isFinite(effectiveLimit) ? Math.max(1, effectiveLimit) : lines.length;
      lines = lines.slice(0, limit);
      overflowHandled = true;
    }

    const height = lines.length * lineHeight * request.style.verticalSafety;
    const measuredWidth = lines.reduce(
      (maximum, line) => Math.max(maximum, this.measureWidth(line, measured.style)),
      0,
    );
    if (overflowHandled) {
      const emittedHeightFits = request.height === undefined || height <= request.height + GEOMETRY_EPSILON;
      const emptyWidth = request.width !== undefined && request.width <= 0 && request.text.length > 0;
      const emittedWidthFits =
        request.width === undefined || request.width <= 0
          ? !emptyWidth
          : measuredWidth <= request.width + GEOMETRY_EPSILON;
      const emittedLineCountFits = lines.length <= authoredLimit;
      overflowed = !(emittedHeightFits && emittedWidthFits && emittedLineCountFits);
    }

    return {
      lines,
      fontSize: chosenSize,
      width: measuredWidth,
      height,
      overflowed,
      truncated,
      fontFamilyUsed: resolvedFont.used,
      fontSubstituted: resolvedFont.substituted,
      fontMissing: resolvedFont.missing,
    };
  }

  /**
   * Rich paragraphs: runs measured in their own weight, slant and family, each
   * paragraph wrapped in `width - indent`, `paragraphGap` added between paragraphs.
   * Overflow policies behave as for plain text; line count limits count every line.
   */
  protected measureRich(request: TextMeasureRequest): TextMeasureResult {
    const paragraphs = request.paragraphs ?? [];
    const gap = Math.max(0, request.paragraphGap ?? 0);
    const startingSize = request.style.fontSize;
    const minimumSize = Math.min(startingSize, request.style.minFontSize);
    const width = request.width ?? Number.POSITIVE_INFINITY;
    const resolvedFont = this.resolveFont(request.style.fontFamily);
    const maxLines = request.maxLines ?? Number.POSITIVE_INFINITY;

    const atSize = (fontSize: number) => {
      const lineHeight = fontSize * request.style.lineHeight * request.style.verticalSafety;
      const laidOut = paragraphs.map((paragraph) => {
        const runs: RichRun[] = paragraph.runs.map((run) => ({
          text: run.text,
          style: {
            fontFamily: run.fontFamily === undefined ? resolvedFont.used : this.resolveFont(run.fontFamily).used,
            fontSize,
            fontWeight: run.fontWeight ?? request.style.fontWeight,
            italic: run.italic ?? request.style.italic,
            letterSpacing: request.style.letterSpacing,
            horizontalSafety: request.style.horizontalSafety,
          },
        }));
        const indent = Math.max(0, paragraph.indent ?? 0);
        const available = Number.isFinite(width) ? Math.max(0, width - indent) : width;
        const lines = wrapRichParagraph(runs, available, this.measureWidth, request.textWrap);
        return { runs, indent, lines, measure: richRangeMeasurer(runs, this.measureWidth) };
      });
      const lineCount = laidOut.reduce((total, paragraph) => total + paragraph.lines.length, 0);
      const naturalHeight = lineCount * lineHeight + gap * Math.max(0, laidOut.length - 1);
      const naturalWidth = laidOut.reduce(
        (maximum, paragraph) =>
          paragraph.lines.reduce(
            (inner, line) => Math.max(inner, paragraph.indent + paragraph.measure.width(line.start, line.end)),
            maximum,
          ),
        0,
      );
      const emptyWidth = request.width !== undefined && request.width <= 0 && request.text.length > 0;
      const fits =
        lineCount <= maxLines &&
        (request.height === undefined || naturalHeight <= request.height + GEOMETRY_EPSILON) &&
        (request.width === undefined || request.width <= 0
          ? !emptyWidth
          : naturalWidth <= request.width + GEOMETRY_EPSILON);
      return { fontSize, lineHeight, laidOut, lineCount, naturalHeight, naturalWidth, fits };
    };

    let measured = atSize(startingSize);
    if (!measured.fits && request.style.overflow === "shrink" && startingSize > minimumSize) {
      let low = minimumSize;
      let high = startingSize;
      let best = atSize(minimumSize);
      for (let iteration = 0; best.fits && iteration < 10 && high - low >= 0.25; iteration += 1) {
        const candidateSize = Math.floor(((low + high) / 2) * 4) / 4;
        if (candidateSize <= low) break;
        const candidate = atSize(candidateSize);
        if (candidate.fits) {
          best = candidate;
          low = candidateSize;
        } else {
          high = candidateSize;
        }
      }
      measured = best;
    }

    // Flatten to emitted lines, then apply truncate/clip by cumulative height.
    type Emitted = { paragraph: number; range: RichLineRange; ellipsisRun?: number };
    let emitted: Emitted[] = measured.laidOut.flatMap((paragraph, index) =>
      paragraph.lines.map((range) => ({ paragraph: index, range })),
    );
    let truncated = false;
    let overflowHandled = false;
    const policy = request.style.overflow;
    if (!measured.fits && (policy === "truncate" || policy === "clip")) {
      const heightLimit = request.height === undefined ? Number.POSITIVE_INFINITY : request.height + GEOMETRY_EPSILON;
      const kept: Emitted[] = [];
      let used = 0;
      for (const line of emitted) {
        const extra = measured.lineHeight + (kept.length > 0 && kept.at(-1)!.paragraph !== line.paragraph ? gap : 0);
        if (kept.length >= maxLines || (kept.length > 0 && used + extra > heightLimit)) break;
        kept.push(line);
        used += extra;
      }
      if (policy === "truncate" && kept.length > 0 && kept.length < emitted.length) {
        const last = kept.at(-1)!;
        const paragraph = measured.laidOut[last.paragraph]!;
        const available = Number.isFinite(width) ? Math.max(0, width - paragraph.indent) : width;
        const shortened = ellipsizeRange(paragraph.runs, last.range, available, this.measureWidth);
        kept[kept.length - 1] = {
          ...last,
          range: { ...last.range, end: shortened.end },
          ellipsisRun: shortened.ellipsisRun,
        };
        truncated = true;
      }
      emitted = kept;
      overflowHandled = true;
    }

    const lineRuns: ComputedLine[] = emitted.map((line) => {
      const segments = measured.laidOut[line.paragraph]!.measure.segments(line.range.start, line.range.end);
      if (line.ellipsisRun !== undefined) {
        const last = segments.at(-1);
        if (last && last.run === line.ellipsisRun) last.text += "…";
        else segments.push({ run: line.ellipsisRun, text: "…" });
      }
      return { paragraph: line.paragraph, first: line.range.first, segments };
    });
    const lines = lineRuns.map((line) => line.segments.map((segment) => segment.text).join(""));
    const paragraphBreaks = lineRuns.reduce(
      (count, line, index) => count + (index > 0 && line.paragraph !== lineRuns[index - 1]!.paragraph ? 1 : 0),
      0,
    );
    const height = lineRuns.length * measured.lineHeight + gap * paragraphBreaks;
    const measuredWidth = emitted.reduce((maximum, line) => {
      const paragraph = measured.laidOut[line.paragraph]!;
      const ellipsis =
        line.ellipsisRun === undefined
          ? 0
          : this.measureWidth("…", paragraph.runs[line.ellipsisRun]?.style ?? paragraph.runs[0]!.style);
      return Math.max(maximum, paragraph.indent + paragraph.measure.width(line.range.start, line.range.end) + ellipsis);
    }, 0);
    let overflowed = !measured.fits;
    if (overflowHandled) {
      const emptyWidth = request.width !== undefined && request.width <= 0 && request.text.length > 0;
      overflowed = !(
        (request.height === undefined || height <= request.height + GEOMETRY_EPSILON) &&
        (request.width === undefined || request.width <= 0
          ? !emptyWidth
          : measuredWidth <= request.width + GEOMETRY_EPSILON) &&
        lineRuns.length <= maxLines
      );
    }
    return {
      lines,
      lineRuns,
      fontSize: measured.fontSize,
      width: measuredWidth,
      height,
      overflowed,
      truncated,
      fontFamilyUsed: resolvedFont.used,
      fontSubstituted: resolvedFont.substituted,
      fontMissing: resolvedFont.missing,
    };
  }
}
