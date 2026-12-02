import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import type { CompileResult } from "@pptx-ui/core";

export {
  applyDeckPatch,
  createDeckSpec,
  compile,
  computeDeckRevision,
  defineTheme,
  fromDeckSpec,
  isDeckSpec,
  toDeckSpec,
  token,
} from "@pptx-ui/core";
export { CHART_KINDS, PRIMITIVE_TYPES, SHAPE_KINDS } from "@pptx-ui/core";
export type {
  BaseStyle,
  ChartKind,
  ChartProps,
  CompileInput,
  ConnectorArrow,
  ConnectorArrowSize,
  ConnectorEndpoint,
  ConnectorPoint,
  ConnectorProps,
  ConnectorRouting,
  DeckOperation,
  DeckPatch,
  DeckSpec,
  LineProps,
  SerializedRawElement,
  ShapeKind,
  ShapeProps,
  TableBorders,
  TableProps,
  TextProps,
  TextRole,
  TextRoleName,
  TextStyle,
  TextWrap,
  ThemeOverride,
  TypographyToken,
} from "@pptx-ui/core";
export { readGuide, type GuideTopic } from "./guide.js";

export {
  Box,
  Connector,
  Column,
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
  Chart,
  Text,
  ThemeProvider,
  renderReactDeck,
  renderReactTree,
  semanticToReactNode,
  useTheme,
} from "@pptx-ui/react";
export {
  Badge,
  Card,
  CardContent,
  CardDescription,
  CardFooter,
  CardHeader,
  CardTitle,
  CodeBlock,
  FeatureRow,
  Flowchart,
  HeroSlide,
  Mark,
  MetricCard,
  MetricGridSlide,
  Pill,
  PipelineSlide,
  SlideFooter,
  SlideHeader,
  Separator,
  StepCard,
  Surface,
  TextBlock,
} from "@pptx-ui/components/react";
export { createBrandTheme, extendTheme, type BrandThemeOptions } from "@pptx-ui/components/themes";
export type {
  BadgeProps,
  CardPartProps,
  CardProps,
  CardTextProps,
  CodeBlockProps,
  FeatureRowProps,
  FlowchartEdge,
  FlowchartNode,
  FlowchartProps,
  FlowchartTone,
  HeroSlideProps,
  MarkProps,
  MetricCardProps,
  MetricGridSlideProps,
  PatternFooter,
  PillProps,
  PipelineSlideProps,
  SeparatorProps,
  SlideFooterProps,
  SlideHeaderProps,
  StepCardProps,
  SurfaceProps,
  TextBlockProps,
} from "@pptx-ui/components/react";
import { compilePresentation, type LayoutSelection, type PresentationInput, type TextSelection } from "@pptx-ui/export";
export { compilePresentation, renderToPptx } from "@pptx-ui/export";
export type {
  LayoutSelection,
  PresentationInput,
  TextSelection,
  PptxExportOptions,
  PptxExportResult,
} from "@pptx-ui/export";
import { renderHtml } from "@pptx-ui/render-html";
import { renderPptx, type EmbeddedPptxSourceOptions, type PptxRenderResult } from "@pptx-ui/render-pptx";
import { createLayoutSnapshot } from "@pptx-ui/testing";

export { renderHtmlDocument } from "@pptx-ui/render-html";

export interface RenderPresentationOptions {
  readonly outputPath: string;
  readonly previewPath?: string | false;
  readonly diagnosticsPath?: string | false;
  readonly layoutSnapshotPath?: string | false;
  readonly cwd?: string;
  readonly layout?: LayoutSelection;
  readonly text?: TextSelection;
  readonly strict?: boolean;
  readonly lint?: boolean;
  readonly writeManifest?: boolean;
  readonly showFrames?: boolean;
  readonly compression?: boolean;
  /** Explicit owned-PPTX source embedding. Plain library exports remain opt-in. */
  readonly embeddedSource?: EmbeddedPptxSourceOptions;
}

export interface RenderPresentationResult {
  readonly compile: CompileResult;
  readonly pptx: PptxRenderResult;
  readonly outputPath: string;
  readonly manifestPath?: string;
  readonly previewPath?: string;
  readonly diagnosticsPath?: string;
  readonly layoutSnapshotPath?: string;
}

function defaultSidecar(outputPath: string, suffix: string): string {
  return outputPath.replace(/\.pptx$/iu, "") + suffix;
}

function reproducibleStats(stats: CompileResult["stats"]): Omit<CompileResult["stats"], "durationMs"> {
  const { durationMs: _durationMs, ...stable } = stats;
  return stable;
}

/**
 * Compiles and writes a presentation in one call while retaining access to the
 * complete compile result and renderer manifest data.
 */
export async function renderPresentation(
  element: PresentationInput,
  options: RenderPresentationOptions,
): Promise<RenderPresentationResult> {
  const outputPath = resolve(options.outputPath);
  await mkdir(dirname(outputPath), { recursive: true });
  const compiled = await compilePresentation(element, options);
  const pptx = await renderPptx(compiled.deck, {
    outputPath,
    ...(options.cwd === undefined ? {} : { cwd: options.cwd }),
    compression: options.compression ?? true,
    writeManifest: options.writeManifest ?? true,
    ...(options.embeddedSource === undefined ? {} : { embeddedSource: options.embeddedSource }),
  });

  let previewPath: string | undefined;
  if (options.previewPath !== false) {
    previewPath = resolve(options.previewPath ?? defaultSidecar(outputPath, ".html"));
    await renderHtml(compiled.deck, {
      outputPath: previewPath,
      diagnostics: compiled.diagnostics,
      ...(options.cwd === undefined ? {} : { cwd: options.cwd }),
      showFrames: options.showFrames ?? false,
    });
  }

  let diagnosticsPath: string | undefined;
  if (options.diagnosticsPath !== false) {
    diagnosticsPath = resolve(options.diagnosticsPath ?? defaultSidecar(outputPath, ".diagnostics.json"));
    await mkdir(dirname(diagnosticsPath), { recursive: true });
    await writeFile(
      diagnosticsPath,
      `${JSON.stringify(
        {
          stats: reproducibleStats(compiled.stats),
          diagnostics: compiled.diagnostics,
          convertedAssets: pptx.convertedAssets,
        },
        null,
        2,
      )}\n`,
      "utf8",
    );
  }

  let layoutSnapshotPath: string | undefined;
  if (options.layoutSnapshotPath !== false) {
    layoutSnapshotPath = resolve(options.layoutSnapshotPath ?? defaultSidecar(outputPath, ".layout.json"));
    await mkdir(dirname(layoutSnapshotPath), { recursive: true });
    await writeFile(layoutSnapshotPath, `${JSON.stringify(createLayoutSnapshot(compiled.deck), null, 2)}\n`, "utf8");
  }

  return {
    compile: compiled,
    pptx,
    outputPath,
    ...(pptx.manifestPath === undefined ? {} : { manifestPath: pptx.manifestPath }),
    ...(previewPath === undefined ? {} : { previewPath }),
    ...(diagnosticsPath === undefined ? {} : { diagnosticsPath }),
    ...(layoutSnapshotPath === undefined ? {} : { layoutSnapshotPath }),
  };
}
