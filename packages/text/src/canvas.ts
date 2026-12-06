import { BaseTextMeasurer } from "./base.js";
import { graphemes, type FontMeasureStyle } from "./wrap.js";

const CSS_PX_PER_POINT = 96 / 72;

interface MeasuringContext {
  font: string;
  measureText(text: string): { width: number };
}

export interface CanvasTextMeasurerOptions {
  fontAliases?: Record<string, string>;
  cacheSize?: number;
  /** A 2D context to measure with. Defaults to an `OffscreenCanvas`, or a detached `<canvas>`. */
  context?: MeasuringContext;
}

function defaultContext(): MeasuringContext {
  const scope = globalThis as {
    OffscreenCanvas?: new (width: number, height: number) => { getContext(type: "2d"): MeasuringContext | null };
    document?: { createElement(tag: "canvas"): { getContext(type: "2d"): MeasuringContext | null } };
  };
  const context = scope.OffscreenCanvas
    ? new scope.OffscreenCanvas(16, 16).getContext("2d")
    : scope.document?.createElement("canvas").getContext("2d");
  if (!context) throw new Error("CanvasTextMeasurer needs a 2D canvas. In Node, use SkiaTextMeasurer.");
  return context;
}

/**
 * Measures text with the browser's own canvas and installed fonts. It is the browser
 * counterpart of `SkiaTextMeasurer`: same wrapping, same point math, different font engine.
 */
export class CanvasTextMeasurer extends BaseTextMeasurer {
  readonly name = "canvas";
  private readonly context: MeasuringContext;
  private readonly cache = new Map<string, number>();
  private readonly cacheSize: number;

  constructor(options: CanvasTextMeasurerOptions = {}) {
    super(options.fontAliases ?? {});
    this.context = options.context ?? defaultContext();
    this.cacheSize = options.cacheSize ?? 20_000;
  }

  protected override resolveFont(requested: string) {
    if (Object.hasOwn(this.fontAliases, requested)) return super.resolveFont(requested);
    // Canvas resolves installed and loaded web fonts itself. FontFaceSet.check
    // cannot distinguish a missing family from one that has already loaded.
    return { requested, used: requested, substituted: false, missing: false };
  }

  protected readonly measureWidth = (text: string, style: FontMeasureStyle): number => {
    if (!text) return 0;
    const key = `${style.fontFamily}|${style.fontSize}|${style.fontWeight}|${style.italic ? 1 : 0}|${style.letterSpacing}|${style.horizontalSafety}|${text}`;
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;

    const sizePx = style.fontSize * CSS_PX_PER_POINT;
    this.context.font = `${style.italic ? "italic" : "normal"} ${style.fontWeight} ${sizePx}px ${JSON.stringify(style.fontFamily)}, sans-serif`;
    const baseWidthPx = this.context.measureText(text).width;
    const letterSpacingPx =
      Math.max(0, (style.letterSpacing === 0 ? 1 : graphemes(text).length) - 1) *
      style.letterSpacing *
      CSS_PX_PER_POINT;
    const widthPt = ((baseWidthPx + letterSpacingPx) / CSS_PX_PER_POINT) * style.horizontalSafety;

    if (this.cacheSize > 0) {
      if (this.cache.size >= this.cacheSize) {
        const first = this.cache.keys().next().value as string | undefined;
        if (first) this.cache.delete(first);
      }
      this.cache.set(key, widthPt);
    }
    return widthPt;
  };
}
