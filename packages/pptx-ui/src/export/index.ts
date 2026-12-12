import {
  compile,
  type CompileInput,
  type CompileResult,
  type Diagnostic,
  type LayoutEngine,
  type TextMeasurer,
} from "@pptx-ui/core";
import { StaticLayoutEngine, YogaLayoutEngine } from "../layout/index.js";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "../text/index.js";
import { finishLint } from "../image-contrast.js";
import type { RemoteImagePolicy } from "@pptx-ui/core/image-files";
import { renderPptxBytes, type PptxBytesOptions, type PptxBytesResult } from "../render-pptx/index.js";

export { createDeckSpec, defineTheme, token } from "@pptx-ui/core";
export type {
  BaseStyle,
  ChartProps,
  CompileInput,
  DeckProps,
  DeckSpec,
  ShapeProps,
  SlideProps,
  TableProps,
  TextProps,
  TextRole,
  TextRoleName,
  TextStyle,
  TextWrap,
  ThemeOverride,
  TypographyToken,
} from "@pptx-ui/core";
export {
  Box,
  Chart,
  Column,
  Connector,
  Deck,
  Grid,
  Group,
  Image,
  Line,
  Notes,
  Row,
  Shape,
  Slide,
  Stack,
  Table,
  Text,
  ThemeProvider,
} from "@pptx-ui/core/jsx";

export type LayoutSelection = "static" | "yoga" | LayoutEngine;
export type TextSelection = "skia" | "heuristic" | TextMeasurer;

export interface PresentationCompileOptions {
  /** Defaults to Yoga. Pass "static" or a custom engine to override it. */
  readonly layout?: LayoutSelection;
  /** Real font metrics by default (Skia in Node, canvas in browsers). */
  readonly text?: TextSelection;
  /** Reject on errors. Warnings remain diagnostics. Defaults to true for PowerPoint export and false for compilation and HTML. */
  readonly strict?: boolean;
  /** Check contrast, overlap and minimum sizes by default. */
  readonly lint?: boolean;
  /** Node only. The folder relative image paths resolve against, for lint and export. Defaults to the working directory. */
  readonly cwd?: string;
  /** Node only. Hosts `https:` images may be downloaded from. Without it, remote images fail the export. */
  readonly remoteImages?: RemoteImagePolicy;
}

export type PptxExportOptions = PresentationCompileOptions & PptxBytesOptions;
export interface PptxExportResult extends PptxBytesResult {
  readonly diagnostics: readonly Diagnostic[];
}

async function resolveLayout(selection: LayoutSelection | undefined): Promise<LayoutEngine> {
  if (typeof selection === "object" && selection !== null) return selection;
  if (selection === "static") return new StaticLayoutEngine();
  return YogaLayoutEngine.create();
}

let skiaText: SkiaTextMeasurer | undefined;

function resolveText(selection: TextSelection | undefined): TextMeasurer {
  if (typeof selection === "object" && selection !== null) return selection;
  return selection === "heuristic" ? new HeuristicTextMeasurer() : (skiaText ??= new SkiaTextMeasurer());
}

/** A React element whose type is a `@pptx-ui/react` component. */
export interface ReactElementInput {
  /**
   * Checked at runtime. Optional here because React's own `ReactElement` type
   * does not declare it, and `toPptx(<Deck>…</Deck>)` must type-check.
   */
  readonly $$typeof?: symbol;
  readonly type: unknown;
  readonly props: unknown;
}

/** Anything `renderToPptx` accepts: JSX/function-call trees, DeckSpec documents or React elements. */
export type PresentationInput = CompileInput | ReactElementInput;

const REACT_ELEMENT_TYPES = new Set([Symbol.for("react.transitional.element"), Symbol.for("react.element")]);

function isReactElement(value: unknown): value is ReactElementInput {
  return (
    typeof value === "object" &&
    value !== null &&
    REACT_ELEMENT_TYPES.has((value as { $$typeof?: symbol }).$$typeof as symbol)
  );
}

/**
 * React decks are evaluated through the optional `@pptx-ui/react` peer, so
 * plain-JavaScript users never load React.
 */
async function semanticInput(input: PresentationInput): Promise<CompileInput> {
  if (!isReactElement(input)) return input;
  const specifier = "@pptx-ui/react";
  let react: { renderReactDeckAsync(element: unknown): Promise<CompileInput> };
  try {
    react = (await import(specifier)) as typeof react;
  } catch (error) {
    throw new Error(
      "This deck is a React element. Install @pptx-ui/react (or import toPptx from pptx-ui, which includes it).",
      { cause: error },
    );
  }
  return react.renderReactDeckAsync(input);
}

export async function compilePresentation(
  input: PresentationInput,
  options: PresentationCompileOptions = {},
): Promise<CompileResult> {
  const lint = options.lint ?? true;
  const strict = options.strict ?? false;
  // Strictness is applied after the image pass so its findings count too.
  const result = compile(await semanticInput(input), {
    layoutEngine: await resolveLayout(options.layout),
    textMeasurer: resolveText(options.text),
    strict: false,
    lint,
  });
  return finishLint(result, { lint, strict }, async (src) => {
    const { imageSourceOptionsFor, readImagePixels } = await import("../render-pptx/assets.js");
    return readImagePixels(src, options.cwd, imageSourceOptionsFor(result.deck, options.remoteImages)(src));
  });
}

/**
 * Compile a deck and return its editable PowerPoint bytes. No files are written.
 * Accepts the same input everywhere: JSX or function-call trees, DeckSpec JSON
 * and, when `@pptx-ui/react` is installed, React elements.
 */
export async function renderToPptx(
  input: PresentationInput,
  options: PptxExportOptions = {},
): Promise<PptxExportResult> {
  const { deck, diagnostics } = await compilePresentation(input, { ...options, strict: options.strict ?? true });
  return { ...(await renderPptxBytes(deck, options)), diagnostics };
}
