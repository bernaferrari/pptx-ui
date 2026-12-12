// The Node build of `pptx-ui`. Browsers load ./browser.ts instead; both export the same names.
import { compilePresentation as compileWithExport, renderToPptx } from "./export/index.js";
import type { CompileResult } from "@pptx-ui/core";
import { renderHtmlDocument } from "./render-html/index.js";
import type {
  CompilePresentationOptions,
  PresentationInput,
  RenderHtmlPreviewOptions,
  ToHtmlOptions,
  ToPptxOptions,
  ToPptxResponseOptions,
} from "./options.js";
import { buildPptxResponse } from "./response.js";

export * from "./shared.js";
export type * from "./options.js";
export { renderHtmlDocument } from "./render-html/index.js";

/** Compile a deck and return its layout and diagnostics without writing anything. */
export function compilePresentation(
  input: PresentationInput,
  options: CompilePresentationOptions = {},
): Promise<CompileResult> {
  return compileWithExport(input, options);
}

/**
 * Compile a deck and return the bytes of an editable `.pptx`. Rejects when the deck
 * has compile errors, such as text that does not fit. Same call in Node and the browser.
 */
export async function toPptx(input: PresentationInput, options: ToPptxOptions = {}): Promise<Uint8Array<ArrayBuffer>> {
  return (await renderToPptx(input, options)).bytes;
}

/** Compile a deck and return a standalone HTML preview string. Same call in Node and the browser. */
export async function toHtml(input: PresentationInput, options: ToHtmlOptions = {}): Promise<string> {
  const compiled = await compilePresentation(input, options);
  return renderHtmlDocument(compiled.deck, {
    diagnostics: compiled.diagnostics,
    ...(options.cwd === undefined ? {} : { cwd: options.cwd }),
    ...(options.showFrames === undefined ? {} : { showFrames: options.showFrames }),
    ...(options.embedImages === undefined ? {} : { embedImages: options.embedImages }),
  });
}

/**
 * Compile a presentation to editable `.pptx` bytes, or to a standalone HTML preview
 * when `{ html: true }` is passed. Mirrors React Email's `render()` ergonomics.
 */
export function render(input: PresentationInput, options: RenderHtmlPreviewOptions): Promise<string>;
export function render(
  input: PresentationInput,
  options?: ToPptxOptions & { readonly html?: false },
): Promise<Uint8Array<ArrayBuffer>>;
/** A runtime format switch requires checking the result before using it as bytes or text. */
export function render(
  input: PresentationInput,
  options: ToHtmlOptions & { readonly html?: boolean },
): Promise<Uint8Array<ArrayBuffer> | string>;
export function render(
  input: PresentationInput,
  options: ToHtmlOptions & { readonly html?: boolean } = {},
): Promise<Uint8Array<ArrayBuffer> | string> {
  if ("html" in options && options.html === true) return toHtml(input, options);
  return toPptx(input, options);
}

/**
 * Compile a deck and return a standard Web `Response` with the `.pptx` MIME type
 * and attachment header, ready for Next.js, Hono, Remix, Cloudflare Workers, Bun, or Deno.
 */
export async function toPptxResponse(input: PresentationInput, options: ToPptxResponseOptions = {}): Promise<Response> {
  const bytes = await toPptx(input, options);
  return buildPptxResponse(bytes, options);
}
