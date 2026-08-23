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

function breakLongToken(
  token: string,
  maxWidth: number,
  style: FontMeasureStyle,
  measure: WidthMeasure,
): string[] {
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

function wrapParagraph(
  paragraph: string,
  maxWidth: number,
  style: FontMeasureStyle,
  measure: WidthMeasure,
): string[] {
  if (paragraph.length === 0) return [""];
  if (!Number.isFinite(maxWidth)) return [paragraph];
  if (maxWidth <= 0) return [paragraph];

  const tokens = paragraph.match(/\s+|\S+/gu) ?? [paragraph];
  const lines: string[] = [];
  let line = "";

  for (const token of tokens) {
    const isWhitespace = /^\s+$/u.test(token);
    if (isWhitespace && line.length === 0) continue;
    const candidate = line + token;
    if (measure(candidate.trimEnd(), style) <= maxWidth) {
      line = candidate;
      continue;
    }

    if (line.trim().length > 0) {
      lines.push(line.trimEnd());
      line = "";
    }

    const normalized = token.trimStart();
    if (!normalized) continue;
    if (measure(normalized, style) <= maxWidth) {
      line = normalized;
      continue;
    }

    const pieces = breakLongToken(normalized, maxWidth, style, measure);
    lines.push(...pieces.slice(0, -1));
    line = pieces.at(-1) ?? "";
  }

  if (line.length > 0) lines.push(line.trimEnd());
  return lines.length > 0 ? lines : [""];
}

export function wrapText(
  text: string,
  maxWidth: number,
  style: FontMeasureStyle,
  measure: WidthMeasure,
): string[] {
  const paragraphs = text.replace(/\r\n?/gu, "\n").split("\n");
  const lines: string[] = [];
  for (let index = 0; index < paragraphs.length; index += 1) {
    const paragraph = paragraphs[index] ?? "";
    lines.push(...wrapParagraph(paragraph, maxWidth, style, measure));
  }
  return lines;
}

export function ellipsize(
  line: string,
  maxWidth: number,
  style: FontMeasureStyle,
  measure: WidthMeasure,
): string {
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
