import type {
  TextMeasureRequest,
  TextMeasureResult,
  TextMeasurer,
} from "@pptx-ui/core";
import { DEFAULT_FONT_ALIASES, resolveFontFamily } from "./fonts.js";
import { ellipsize, wrapText, type FontMeasureStyle, type WidthMeasure } from "./wrap.js";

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
    const startingSize = Math.max(request.style.fontSize, request.style.minFontSize);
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
      const naturalWidth = lines.reduce(
        (maximum, line) => Math.max(maximum, this.measureWidth(line, style)),
        0,
      );
      const maxLines = request.maxLines ?? Number.POSITIVE_INFINITY;
      const lineFits = lines.length <= maxLines;
      const emptyWidth = request.width !== undefined && request.width <= 0 && request.text.length > 0;
      const heightFits = request.height === undefined || naturalHeight <= request.height + GEOMETRY_EPSILON;
      const widthFits = request.width === undefined || request.width <= 0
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
      for (let iteration = 0; iteration < 10; iteration += 1) {
        const candidateSize = Math.round(((low + high) / 2) * 4) / 4;
        const candidate = atSize(candidateSize);
        if (candidate.fits) {
          best = candidate;
          low = candidateSize;
        } else {
          high = candidateSize;
        }
      }
      measured = best;
      chosenSize = Math.max(minimumSize, low);
      measured = atSize(chosenSize);
    }

    let lines = measured.lines;
    let truncated = false;
    let overflowed = !measured.fits;
    let overflowHandled = false;
    const lineHeight = chosenSize * request.style.lineHeight;
    const lineBoxHeight = lineHeight * request.style.verticalSafety;
    const heightLimit = request.height === undefined || request.height === Number.POSITIVE_INFINITY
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
      const emittedHeightFits = request.height === undefined
        || height <= request.height + GEOMETRY_EPSILON;
      const emptyWidth = request.width !== undefined
        && request.width <= 0
        && request.text.length > 0;
      const emittedWidthFits = request.width === undefined || request.width <= 0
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
}
