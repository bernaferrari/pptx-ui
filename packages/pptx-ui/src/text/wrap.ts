import type { TextWrap } from "@pptx-ui/core";

export interface FontMeasureStyle {
  fontFamily: string;
  fontSize: number;
  fontWeight: number;
  italic: boolean;
  letterSpacing: number;
  horizontalSafety: number;
}

export type WidthMeasure = (text: string, style: FontMeasureStyle) => number;

const graphemeSegmenter = new Intl.Segmenter(undefined, { granularity: "grapheme" });

export function graphemes(text: string): string[] {
  return Array.from(graphemeSegmenter.segment(text), ({ segment }) => segment);
}

function breakLongToken(token: string, maxWidth: number, style: FontMeasureStyle, measure: WidthMeasure): string[] {
  const pieces: string[] = [];
  let current = "";
  for (const segment of graphemeSegmenter.segment(token)) {
    const candidate = current + segment.segment;
    if (current && measure(candidate, style) > maxWidth) {
      pieces.push(current);
      current = segment.segment;
    } else {
      current = candidate;
    }
  }
  if (current) pieces.push(current);
  return pieces;
}

// Chinese and Japanese break between characters. Hangul keeps spaces as its
// break points, like Latin text.
const IDEOGRAPHIC = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u3000-\u303f\uff00-\uffef]/u;
// Kinsoku: these never start a line...
const NO_LINE_START = new Set(
  "、。，．・：；？！ー々〆ゝゞヽヾぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ）〕］｝〉》」』】〙〗〟’”｠»,.:;?!)]}%",
);
// ...and these never end one.
const NO_LINE_END = new Set("（〔［｛〈《「『【〘〖〝‘“｟«([{");

// Thai, Lao, Khmer and Myanmar write words without spaces; break at dictionary word boundaries.
const UNSPACED = /[\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
const wordSegmenter = new Intl.Segmenter(undefined, { granularity: "word" });

/** Split one whitespace-free token at the break opportunities CJK and Southeast Asian text allow. */
function breakUnits(token: string): string[] {
  if (UNSPACED.test(token) && !IDEOGRAPHIC.test(token)) {
    return Array.from(wordSegmenter.segment(token), ({ segment }) => segment);
  }
  if (!IDEOGRAPHIC.test(token)) return [token];
  const units: string[] = [];
  let latin = "";
  for (const { segment } of graphemeSegmenter.segment(token)) {
    if (IDEOGRAPHIC.test(segment) || NO_LINE_START.has(segment) || NO_LINE_END.has(segment)) {
      if (latin) units.push(latin);
      latin = "";
      units.push(segment);
    } else {
      latin += segment;
    }
  }
  if (latin) units.push(latin);
  const merged: string[] = [];
  for (const unit of units) {
    const previous = merged.at(-1);
    const glued =
      previous !== undefined && (NO_LINE_START.has([...unit][0] ?? "") || NO_LINE_END.has([...previous].at(-1) ?? ""));
    if (glued) merged[merged.length - 1] = previous + unit;
    else merged.push(unit);
  }
  return merged;
}

function wrapParagraph(paragraph: string, maxWidth: number, style: FontMeasureStyle, measure: WidthMeasure): string[] {
  if (paragraph.length === 0) return [""];
  if (!Number.isFinite(maxWidth)) return [paragraph];
  if (maxWidth <= 0) return [paragraph];

  // NBSP and narrow NBSP join words into one token, as in "10\u00a0am" or "25\u202fkg".
  const tokens = (paragraph.match(/[^\S\u00a0\u202f]+|[\S\u00a0\u202f]+/gu) ?? []).flatMap((token) =>
    /^[^\S\u00a0\u202f]/u.test(token) ? [token] : breakUnits(token),
  );
  const lines: string[] = [];
  let line = "";
  let space = "";

  for (const token of tokens) {
    if (/^[^\S\u00a0\u202f]/u.test(token)) {
      space = line ? token : "";
      continue;
    }

    const candidate = line + space + token;
    space = "";
    if (measure(candidate, style) <= maxWidth) {
      line = candidate;
      continue;
    }

    if (line) lines.push(line);
    if (measure(token, style) <= maxWidth) {
      line = token;
      continue;
    }

    const pieces = breakLongToken(token, maxWidth, style, measure);
    lines.push(...pieces.slice(0, -1));
    line = pieces.at(-1) ?? "";
  }

  if (line) lines.push(line);
  return lines.length > 0 ? lines : [""];
}

// Find the narrowest measure that keeps the original line count. Never introduce
// a new break inside a word or a nonbreaking phrase just to even up the lines.
function balanceParagraph(
  paragraph: string,
  maxWidth: number,
  style: FontMeasureStyle,
  measure: WidthMeasure,
  lines: string[],
): string[] {
  if (lines.length < 2) return lines;
  let low = 0;
  for (const word of paragraph.matchAll(/[\S\u00a0\u202f]+/gu)) {
    for (const unit of breakUnits(word[0])) low = Math.max(low, measure(unit, style));
  }
  let high = maxWidth;
  let best = lines;
  for (let step = 0; step < 16 && high - low > 0.1; step++) {
    const width = (low + high) / 2;
    const candidate = wrapParagraph(paragraph, width, style, measure);
    if (candidate.length === lines.length) {
      best = candidate;
      high = width;
    } else {
      low = width;
    }
  }
  return best;
}

export function wrapText(
  text: string,
  maxWidth: number,
  style: FontMeasureStyle,
  measure: WidthMeasure,
  textWrap: TextWrap = "wrap",
): string[] {
  // Yoga returns intrinsic widths as float32. One float32 rounding step must
  // not split the final grapheme when the renderer measures that same word again.
  const wrapWidth = maxWidth + Math.abs(maxWidth) * 2 ** -23;
  const paragraphs = text.replace(/\r\n?/gu, "\n").split("\n");
  const lines: string[] = [];
  for (let index = 0; index < paragraphs.length; index += 1) {
    const paragraph = paragraphs[index] ?? "";
    const wrapped = wrapParagraph(paragraph, wrapWidth, style, measure);
    const result = textWrap === "balance" ? balanceParagraph(paragraph, wrapWidth, style, measure, wrapped) : wrapped;
    for (const line of result) lines.push(line);
  }
  return lines;
}

export function ellipsize(line: string, maxWidth: number, style: FontMeasureStyle, measure: WidthMeasure): string {
  const ellipsis = "…";
  if (measure(line + ellipsis, style) <= maxWidth) return line + ellipsis;
  const segments = [...graphemeSegmenter.segment(line)].map((segment) => segment.segment);
  while (segments.length > 0) {
    segments.pop();
    const candidate = `${segments.join("").trimEnd()}${ellipsis}`;
    if (measure(candidate, style) <= maxWidth) return candidate;
  }
  return ellipsis;
}

/** One run of a rich paragraph, with the style its glyphs are measured in. */
export interface RichRun {
  text: string;
  style: FontMeasureStyle;
}

/** A laid-out line as offsets into the paragraph's concatenated run text. */
export interface RichLineRange {
  start: number;
  end: number;
  /** True when the line starts its paragraph (a forced "\n" break does not). */
  first: boolean;
}

/** Measures `[start, end)` of a rich paragraph by summing each run's slice in its own style. */
export function richRangeMeasurer(runs: readonly RichRun[], measure: WidthMeasure) {
  const starts: number[] = [];
  let offset = 0;
  for (const run of runs) {
    starts.push(offset);
    offset += run.text.length;
  }
  const text = runs.map((run) => run.text).join("");
  const width = (start: number, end: number): number => {
    let total = 0;
    for (let index = 0; index < runs.length; index += 1) {
      const runStart = starts[index]!;
      const run = runs[index]!;
      const from = Math.max(start, runStart);
      const to = Math.min(end, runStart + run.text.length);
      if (to > from) total += measure(text.slice(from, to), run.style);
    }
    return total;
  };
  const segments = (start: number, end: number): { run: number; text: string }[] => {
    const result: { run: number; text: string }[] = [];
    for (let index = 0; index < runs.length; index += 1) {
      const runStart = starts[index]!;
      const from = Math.max(start, runStart);
      const to = Math.min(end, runStart + runs[index]!.text.length);
      if (to > from) result.push({ run: index, text: text.slice(from, to) });
    }
    return result;
  };
  return { text, width, segments };
}

interface Token {
  start: number;
  end: number;
  space: boolean;
}

function tokenize(text: string, start: number, end: number): Token[] {
  const tokens: Token[] = [];
  const pattern = /[^\S\u00a0\u202f]+|[\S\u00a0\u202f]+/gu;
  const slice = text.slice(start, end);
  for (const match of slice.matchAll(pattern)) {
    const tokenStart = start + (match.index ?? 0);
    const value = match[0];
    if (/^[^\S\u00a0\u202f]/u.test(value)) {
      tokens.push({ start: tokenStart, end: tokenStart + value.length, space: true });
      continue;
    }
    let unitStart = tokenStart;
    for (const unit of breakUnits(value)) {
      tokens.push({ start: unitStart, end: unitStart + unit.length, space: false });
      unitStart += unit.length;
    }
  }
  return tokens;
}

/** The same greedy algorithm as `wrapParagraph`, over offsets so runs can change style mid-line. */
function wrapRange(
  text: string,
  start: number,
  end: number,
  maxWidth: number,
  width: (start: number, end: number) => number,
): [number, number][] {
  if (end <= start) return [[start, start]];
  if (!Number.isFinite(maxWidth) || maxWidth <= 0) return [[start, end]];
  const lines: [number, number][] = [];
  let line: [number, number] | undefined;
  for (const token of tokenize(text, start, end)) {
    if (token.space) continue;
    const candidate: [number, number] = line ? [line[0], token.end] : [token.start, token.end];
    if (width(candidate[0], candidate[1]) <= maxWidth) {
      line = candidate;
      continue;
    }
    if (line) lines.push(line);
    if (width(token.start, token.end) <= maxWidth) {
      line = [token.start, token.end];
      continue;
    }
    let pieceStart = token.start;
    let pieceEnd = token.start;
    for (const segment of graphemeSegmenter.segment(text.slice(token.start, token.end))) {
      const next = pieceEnd + segment.segment.length;
      if (pieceEnd > pieceStart && width(pieceStart, next) > maxWidth) {
        lines.push([pieceStart, pieceEnd]);
        pieceStart = pieceEnd;
      }
      pieceEnd = next;
    }
    line = [pieceStart, pieceEnd];
  }
  if (line) lines.push(line);
  return lines.length > 0 ? lines : [[start, start]];
}

/**
 * Wrap one rich paragraph. A "\n" inside the runs is a forced line break that
 * stays in the same paragraph (a list item keeps one marker).
 */
export function wrapRichParagraph(
  runs: readonly RichRun[],
  maxWidth: number,
  measure: WidthMeasure,
  textWrap: TextWrap = "wrap",
): RichLineRange[] {
  const { text, width } = richRangeMeasurer(runs, measure);
  const wrapWidth = maxWidth + Math.abs(maxWidth) * 2 ** -23;
  const result: RichLineRange[] = [];
  let blockStart = 0;
  const blocks: [number, number][] = [];
  for (let index = 0; index <= text.length; index += 1) {
    if (index === text.length || text[index] === "\n") {
      blocks.push([blockStart, index]);
      blockStart = index + 1;
    }
  }
  for (const [start, end] of blocks) {
    let lines = wrapRange(text, start, end, wrapWidth, width);
    if (textWrap === "balance" && lines.length >= 2) {
      let low = 0;
      for (const token of tokenize(text, start, end)) {
        if (!token.space) low = Math.max(low, width(token.start, token.end));
      }
      let high = wrapWidth;
      for (let step = 0; step < 16 && high - low > 0.1; step++) {
        const candidateWidth = (low + high) / 2;
        const candidate = wrapRange(text, start, end, candidateWidth, width);
        if (candidate.length === lines.length) {
          lines = candidate;
          high = candidateWidth;
        } else {
          low = candidateWidth;
        }
      }
    }
    for (const [lineStart, lineEnd] of lines) {
      result.push({ start: lineStart, end: lineEnd, first: result.length === 0 });
    }
  }
  return result;
}

/** Shorten a rich line from its end until it and an ellipsis fit; the ellipsis takes the last run's style. */
export function ellipsizeRange(
  runs: readonly RichRun[],
  line: RichLineRange,
  maxWidth: number,
  measure: WidthMeasure,
): { end: number; ellipsisRun: number } {
  const { text, width, segments } = richRangeMeasurer(runs, measure);
  const lastRun = (end: number) => segments(line.start, end).at(-1)?.run ?? Math.max(0, runs.length - 1);
  const ellipsisWidth = (end: number) => measure("…", runs[lastRun(end)]?.style ?? runs[0]!.style);
  if (width(line.start, line.end) + ellipsisWidth(line.end) <= maxWidth) {
    return { end: line.end, ellipsisRun: lastRun(line.end) };
  }
  const boundaries = [line.start];
  for (const segment of graphemeSegmenter.segment(text.slice(line.start, line.end))) {
    boundaries.push(boundaries.at(-1)! + segment.segment.length);
  }
  for (let index = boundaries.length - 2; index >= 0; index -= 1) {
    let end = boundaries[index]!;
    while (end > line.start && /\s/u.test(text[end - 1] ?? "")) end -= 1;
    if (width(line.start, end) + ellipsisWidth(end) <= maxWidth) return { end, ellipsisRun: lastRun(end) };
  }
  return { end: line.start, ellipsisRun: lastRun(line.start) };
}
