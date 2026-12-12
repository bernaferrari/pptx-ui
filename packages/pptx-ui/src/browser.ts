// The browser build of `pptx-ui`, picked by the `browser` export condition.
// It exports the same names as ./index.ts but never loads Skia or `node:` modules.
import { compile, type CompileInput, type CompileResult, type LayoutDeck } from "@pptx-ui/core";
import { StaticLayoutEngine, YogaLayoutEngine } from "./layout/index.js";
import { drawHtmlDocument } from "./render-html/drawing.js";
import { renderBrowserPptx } from "./render-pptx/browser.js";
import { renderReactDeckAsync } from "@pptx-ui/react";
import { CanvasTextMeasurer } from "./text/canvas.js";
import { HeuristicTextMeasurer } from "./text/heuristic.js";
import type {
  CompilePresentationOptions,
  LayoutSelection,
  PresentationInput,
  RenderHtmlPreviewOptions,
  TextSelection,
  ToHtmlOptions,
  ToPptxOptions,
  ToPptxResponseOptions,
} from "./options.js";
import { buildPptxResponse } from "./response.js";
import { decodeImageInBrowser, finishLint } from "./image-contrast.js";

export * from "./shared.js";
export type * from "./options.js";

const REACT_ELEMENT_TYPES = new Set([Symbol.for("react.transitional.element"), Symbol.for("react.element")]);

async function semanticInput(input: PresentationInput): Promise<CompileInput> {
  const type = (input as { $$typeof?: symbol }).$$typeof;
  return type !== undefined && REACT_ELEMENT_TYPES.has(type)
    ? renderReactDeckAsync(input as never)
    : (input as CompileInput);
}

async function layoutEngine(selection: LayoutSelection | undefined) {
  if (typeof selection === "object" && selection !== null) return selection;
  return selection === "static" ? new StaticLayoutEngine() : YogaLayoutEngine.create();
}

function textMeasurer(selection: TextSelection | undefined) {
  if (typeof selection === "object" && selection !== null) return selection;
  return selection === "heuristic" ? new HeuristicTextMeasurer() : new CanvasTextMeasurer();
}

/** Compile a deck and return its layout and diagnostics without writing anything. */
export async function compilePresentation(
  input: PresentationInput,
  options: CompilePresentationOptions = {},
): Promise<CompileResult> {
  const lint = options.lint ?? true;
  const result = compile(await semanticInput(input), {
    layoutEngine: await layoutEngine(options.layout),
    textMeasurer: textMeasurer(options.text),
    strict: false,
    lint,
  });
  return finishLint(result, { lint, strict: options.strict ?? false }, (src) => decodeImageInBrowser(src));
}

/**
 * Compile a deck and return the bytes of an editable `.pptx`. Rejects when the deck
 * has compile errors, such as text that does not fit. Images must be PNG or JPEG data URLs.
 */
export async function toPptx(input: PresentationInput, options: ToPptxOptions = {}): Promise<Uint8Array<ArrayBuffer>> {
  const { deck } = await compilePresentation(input, { ...options, strict: options.strict ?? true });
  return renderBrowserPptx(deck);
}

/** A standalone HTML preview of a compiled deck. Images must already be URLs the page can load. */
export function renderHtmlDocument(
  deck: LayoutDeck,
  options: Parameters<typeof drawHtmlDocument>[1] = {},
): Promise<string> {
  return drawHtmlDocument(deck, options, async (node) => node.image?.src ?? "");
}

/** Compile a deck and return a standalone HTML preview string. Same call in Node and the browser. */
export async function toHtml(input: PresentationInput, options: ToHtmlOptions = {}): Promise<string> {
  const compiled = await compilePresentation(input, options);
  return renderHtmlDocument(compiled.deck, {
    diagnostics: compiled.diagnostics,
    ...(options.showFrames === undefined ? {} : { showFrames: options.showFrames }),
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
