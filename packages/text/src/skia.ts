import { createRequire } from "node:module";
import { BaseTextMeasurer } from "./base.js";
import type { FontMeasureStyle } from "./wrap.js";

const CSS_PX_PER_POINT = 96 / 72;
const require = createRequire(import.meta.url);

function createMeasureContext(): { font: string; measureText(text: string): { width: number } } {
  const { Canvas } = require("skia-canvas") as {
    Canvas: new (width: number, height: number) => {
      getContext(kind: "2d"): { font: string; measureText(text: string): { width: number } };
    };
  };
  return new Canvas(16, 16).getContext("2d");
}

export interface SkiaTextMeasurerOptions {
  fontAliases?: Record<string, string>;
  cacheSize?: number;
}

export class SkiaTextMeasurer extends BaseTextMeasurer {
  readonly name = "skia-canvas";
  private readonly context: { font: string; measureText(text: string): { width: number } };
  private readonly aliases: Record<string, string>;
  private readonly cache = new Map<string, number>();
  private readonly cacheSize: number;

  constructor(options: SkiaTextMeasurerOptions = {}) {
    super();
    this.context = createMeasureContext();
    this.aliases = {
      Arial: "Liberation Sans",
      "Courier New": "Liberation Mono",
      Georgia: "Liberation Serif",
      ...options.fontAliases,
    };
    this.cacheSize = options.cacheSize ?? 20_000;
  }

  protected readonly measureWidth = (text: string, style: FontMeasureStyle): number => {
    if (!text) return 0;
    const family = this.aliases[style.fontFamily] ?? style.fontFamily;
    const key = `${family}|${style.fontSize}|${style.fontWeight}|${style.italic ? 1 : 0}|${style.letterSpacing}|${text}`;
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;

    const sizePx = style.fontSize * CSS_PX_PER_POINT;
    const fontStyle = style.italic ? "italic" : "normal";
    this.context.font = `${fontStyle} ${style.fontWeight} ${sizePx}px "${family}"`;
    const baseWidthPx = this.context.measureText(text).width;
    const letterSpacingPx = Math.max(0, text.length - 1) * style.letterSpacing * CSS_PX_PER_POINT;
    const widthPt = ((baseWidthPx + letterSpacingPx) / CSS_PX_PER_POINT) * style.horizontalSafety;

    if (this.cache.size >= this.cacheSize) {
      const first = this.cache.keys().next().value as string | undefined;
      if (first) this.cache.delete(first);
    }
    this.cache.set(key, widthPt);
    return widthPt;
  };
}
