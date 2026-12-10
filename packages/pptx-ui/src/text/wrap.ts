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
