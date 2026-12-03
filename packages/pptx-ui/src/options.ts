import type { LayoutEngine, TextMeasurer } from "@pptx-ui/core";

export type { PresentationInput } from "@pptx-ui/export";

/** `"yoga"` (the default) or `"static"`, or your own engine. */
export type LayoutSelection = "static" | "yoga" | LayoutEngine;
/**
 * How text is measured. `"skia"` (the default) uses real fonts: Skia in Node, the
 * browser's canvas in a browser. `"heuristic"` estimates widths without fonts.
 */
export type TextSelection = "skia" | "heuristic" | TextMeasurer;

export interface CompilePresentationOptions {
  readonly layout?: LayoutSelection;
  readonly text?: TextSelection;
  /** Treat warnings as errors. Off for `compilePresentation`, on for `toPptx`. */
  readonly strict?: boolean;
  /** Run the deck lints (contrast, overlap, minimum sizes). On by default. */
  readonly lint?: boolean;
}

export interface ToPptxOptions extends CompilePresentationOptions {
  /** Node only: the folder relative image paths resolve against. Defaults to the working directory. */
  readonly cwd?: string;
}
