import type { PresentationCompileOptions } from "./export/index.js";

export type { LayoutSelection, PresentationInput, TextSelection } from "./export/index.js";

/** Shared compilation settings for the Node and browser entry points. */
export interface CompilePresentationOptions extends PresentationCompileOptions {}

export type ToPptxOptions = CompilePresentationOptions;

export interface ToHtmlOptions extends CompilePresentationOptions {
  /** Overlay layout frame outlines on the HTML preview. */
  readonly showFrames?: boolean;
  /** Node only: embed local images as data URLs. On by default. */
  readonly embedImages?: boolean;
}

export interface RenderHtmlPreviewOptions extends ToHtmlOptions {
  /** Return a standalone HTML preview instead of `.pptx` bytes. */
  readonly html: true;
}

export interface ToPptxResponseOptions extends ToPptxOptions {
  /** Attachment filename for `Content-Disposition`. Defaults to `"presentation.pptx"`. */
  readonly filename?: string;
  /** HTTP status code for the returned `Response`. Defaults to `200`. */
  readonly status?: number;
  /** Additional headers merged onto the returned `Response`. */
  readonly headers?: HeadersInit;
}
