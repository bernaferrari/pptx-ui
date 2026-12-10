import { createRequire } from "node:module";
import { resolve } from "node:path";
import type { FontRegistration } from "@pptx-ui/core";
import type { ResolvedFontFamily } from "./fonts.js";
import { BaseTextMeasurer } from "./base.js";
import { graphemes, type FontMeasureStyle } from "./wrap.js";

const CSS_PX_PER_POINT = 96 / 72;
const require = createRequire(import.meta.url);

export interface SkiaTextMeasurerOptions {
  fontAliases?: Record<string, string>;
  cacheSize?: number;
}

export class SkiaTextMeasurer extends BaseTextMeasurer {
  readonly name = "skia-canvas";
  private readonly context: { font: string; measureText(text: string): { width: number } };
  private readonly fontLibrary: Pick<typeof import("skia-canvas").FontLibrary, "has" | "use">;
  private readonly registeredFiles = new Set<string>();
  private readonly families = new Map<string, ResolvedFontFamily>();
  private readonly cache = new Map<string, number>();
  private readonly cacheSize: number;

  constructor(options: SkiaTextMeasurerOptions = {}) {
    super(options.fontAliases ?? {});
    const { Canvas, FontLibrary } = require("skia-canvas") as typeof import("skia-canvas");
    this.context = new Canvas(16, 16).getContext("2d");
    this.fontLibrary = FontLibrary;
    this.cacheSize = options.cacheSize ?? 20_000;
  }

  /** Load registered font files. Relative paths resolve against the process working directory. */
  registerFonts(fonts: readonly FontRegistration[]): void {
    for (const font of fonts) {
      const paths = (font.files ?? [])
        .map((file) => resolve(file.path))
        .filter((path) => !this.registeredFiles.has(`${font.family}\0${path}`));
      if (paths.length === 0) continue;
      this.fontLibrary.use(font.family, paths);
      for (const path of paths) this.registeredFiles.add(`${font.family}\0${path}`);
      this.families.delete(font.family);
      this.cache.clear();
    }
  }

  protected override resolveFont(requested: string): ResolvedFontFamily {
    const cached = this.families.get(requested);
    if (cached) return cached;
    const resolved =
      !Object.hasOwn(this.fontAliases, requested) && this.fontLibrary.has(requested)
        ? { requested, used: requested, substituted: false, missing: false }
        : super.resolveFont(requested);
    this.families.set(requested, resolved);
    return resolved;
  }

  protected readonly measureWidth = (text: string, style: FontMeasureStyle): number => {
    if (!text) return 0;
    const family = style.fontFamily;
    const key = `${family}|${style.fontSize}|${style.fontWeight}|${style.italic ? 1 : 0}|${style.letterSpacing}|${style.horizontalSafety}|${text}`;
    const cached = this.cache.get(key);
    if (cached !== undefined) return cached;

    const sizePx = style.fontSize * CSS_PX_PER_POINT;
    const fontStyle = style.italic ? "italic" : "normal";
    this.context.font = `${fontStyle} ${style.fontWeight} ${sizePx}px "${family}"`;
    const baseWidthPx = this.context.measureText(text).width;
    const letterSpacingPx =
      Math.max(0, (style.letterSpacing === 0 ? 1 : graphemes(text).length) - 1) *
      style.letterSpacing *
      CSS_PX_PER_POINT;
    const widthPt = ((baseWidthPx + letterSpacingPx) / CSS_PX_PER_POINT) * style.horizontalSafety;

    if (this.cacheSize <= 0) return widthPt;
    if (this.cache.size >= this.cacheSize) {
      const first = this.cache.keys().next().value as string | undefined;
      if (first) this.cache.delete(first);
    }
    this.cache.set(key, widthPt);
    return widthPt;
  };
}
