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
  readonly layout?: LayoutSelection;
  readonly text?: TextSelection;
  readonly strict?: boolean;
  readonly lint?: boolean;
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
  readonly $$typeof: symbol;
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
  let react: { renderReactDeck(element: unknown): CompileInput };
  try {
    react = (await import(specifier)) as typeof react;
  } catch (error) {
    throw new Error(
      "This deck is a React element. Install @pptx-ui/react (or import toPptx from pptx-ui, which includes it).",
      { cause: error },
    );
  }
  return react.renderReactDeck(input);
}

export async function compilePresentation(
  input: PresentationInput,
  options: PresentationCompileOptions = {},
): Promise<CompileResult> {
  return compile(await semanticInput(input), {
    layoutEngine: await resolveLayout(options.layout),
    textMeasurer: resolveText(options.text),
    strict: options.strict ?? false,
    lint: options.lint ?? true,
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
