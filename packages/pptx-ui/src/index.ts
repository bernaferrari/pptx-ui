// The Node build of `pptx-ui`. Browsers load ./browser.ts instead; both export the same names.
import { compilePresentation as compileWithExport, renderToPptx } from "@pptx-ui/export";
import type { CompileResult } from "@pptx-ui/core";
import type { CompilePresentationOptions, PresentationInput, ToPptxOptions } from "./options.js";

export * from "./shared.js";
export type * from "./options.js";
export { renderHtmlDocument } from "@pptx-ui/render-html";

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
