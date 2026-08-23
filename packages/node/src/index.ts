import { mkdir, stat, writeFile } from "node:fs/promises";
import { dirname, isAbsolute, relative, resolve } from "node:path";
import {
  compile,
  fromDeckSpec,
  parseStudioCompileRequest,
  type DeckSpec,
  type CompileInput,
  type CompileResult,
  type LayoutEngine,
  type TextMeasurer,
} from "@pptx-ui/core";

export {
  applyDeckPatch,
  compile,
  computeDeckRevision,
  fromDeckSpec,
  isDeckSpec,
  toDeckSpec,
} from "@pptx-ui/core";
export type { CompileInput, DeckSpec } from "@pptx-ui/core";
export {
  Box,
  Column,
  Deck,
  Grid,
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
} from "@pptx-ui/jsx";
import { StaticLayoutEngine, YogaLayoutEngine } from "@pptx-ui/layout";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "@pptx-ui/text";
import { renderHtml } from "@pptx-ui/render-html";
import {
  readOwnedSourcePackage,
  renderPptx,
  type EmbeddedPptxSourceOptions,
  type OwnedPptxInvalidCode,
  type OwnedPptxSafetyLimits,
  type OwnedSourcePatternVersion,
  type PptxRenderResult,
} from "@pptx-ui/render-pptx";
import { createLayoutSnapshot } from "@pptx-ui/testing";

export * from "./tsx-writeback.js";
export * from "./template-bridge.js";

export type LayoutSelection = "static" | "yoga" | LayoutEngine;
export type TextSelection = "skia" | "heuristic" | TextMeasurer;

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

export type PresentationRunArtifactKind =
  | "pptx"
  | "html"
  | "manifest"
  | "diagnostics"
  | "layout"
  | "deckspec";

export interface PresentationRunArtifact {
  readonly kind: PresentationRunArtifactKind;
  readonly path: string;
  readonly mediaType: string;
  readonly bytes: number;
}

export interface RenderPresentationRunOptions {
  /** Internally selected run directory. Never accept this value from a browser request. */
  readonly outputDirectory: string;
  /** Canonical source document to preserve beside a target-derived compile document. */
  readonly sourceDocument?: import("@pptx-ui/core").DeckSpec;
  readonly cwd?: string;
  readonly layout?: LayoutSelection;
  readonly text?: TextSelection;
  readonly strict?: boolean;
  readonly lint?: boolean;
  readonly showFrames?: boolean;
  readonly compression?: boolean;
  /** Required to embed `sourceDocument` into the Studio-owned PPTX artifact. */
  readonly ownedSource?: Readonly<{
    target: import("@pptx-ui/core").StudioTarget;
    targetComposerVersion: number;
    patterns?: readonly OwnedSourcePatternVersion[];
    externalSource?: string;
  }>;
}

export interface RenderPresentationRunResult {
  readonly compile: CompileResult;
  readonly sourceRevision: string;
  readonly compiledRevision: string;
  readonly artifacts: readonly PresentationRunArtifact[];
}

async function resolveLayout(selection: LayoutSelection | undefined): Promise<LayoutEngine> {
  if (typeof selection === "object") return selection;
  if (selection === "static") return new StaticLayoutEngine();
  return YogaLayoutEngine.create();
}

function resolveText(selection: TextSelection | undefined): TextMeasurer {
  if (typeof selection === "object") return selection;
  if (selection === "heuristic") return new HeuristicTextMeasurer();
  return new SkiaTextMeasurer();
}

function defaultSidecar(outputPath: string, suffix: string): string {
  return outputPath.replace(/\.pptx$/iu, "") + suffix;
}

/**
 * Compiles and writes a presentation in one call while retaining access to the
 * complete compile result and renderer manifest data.
 */
export async function renderPresentation(
  element: CompileInput,
  options: RenderPresentationOptions,
): Promise<RenderPresentationResult> {
  const outputPath = resolve(options.outputPath);
  await mkdir(dirname(outputPath), { recursive: true });
  const compiled = compile(element, {
    layoutEngine: await resolveLayout(options.layout),
    textMeasurer: resolveText(options.text),
    strict: options.strict ?? false,
    lint: options.lint ?? true,
  });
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
    await writeFile(diagnosticsPath, `${JSON.stringify({
      stats: compiled.stats,
      diagnostics: compiled.diagnostics,
      convertedAssets: pptx.convertedAssets,
    }, null, 2)}\n`, "utf8");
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

/**
 * Writes the complete, fixed-name artifact set for one isolated Studio run.
 *
 * This facade intentionally accepts a directory only from trusted Node callers.
 * HTTP clients receive allowlisted artifact descriptors and never provide paths.
 */
export async function renderPresentationRun(
  compiledDocument: import("@pptx-ui/core").DeckSpec,
  options: RenderPresentationRunOptions,
): Promise<RenderPresentationRunResult> {
  if (!isAbsolute(options.outputDirectory)) {
    throw new Error("renderPresentationRun requires an internally selected absolute outputDirectory.");
  }
  const outputDirectory = resolve(options.outputDirectory);
  await mkdir(outputDirectory, { recursive: true });

  const outputPath = resolve(outputDirectory, "deck.pptx");
  const previewPath = resolve(outputDirectory, "preview.html");
  const diagnosticsPath = resolve(outputDirectory, "diagnostics.json");
  const layoutSnapshotPath = resolve(outputDirectory, "layout.json");
  const deckSpecPath = resolve(outputDirectory, "document.pptx-ui.json");

  const rendered = await renderPresentation(compiledDocument, {
    outputPath,
    previewPath,
    diagnosticsPath,
    layoutSnapshotPath,
    ...(options.cwd === undefined ? {} : { cwd: options.cwd }),
    ...(options.layout === undefined ? {} : { layout: options.layout }),
    ...(options.text === undefined ? {} : { text: options.text }),
    strict: options.strict ?? false,
    lint: options.lint ?? true,
    writeManifest: true,
    showFrames: options.showFrames ?? false,
    compression: options.compression ?? true,
    ...(options.sourceDocument === undefined || options.ownedSource === undefined ? {} : {
      embeddedSource: {
        document: options.sourceDocument,
        target: options.ownedSource.target,
        targetComposerVersion: options.ownedSource.targetComposerVersion,
        ...(options.ownedSource.patterns === undefined ? {} : { patterns: options.ownedSource.patterns }),
        ...(options.ownedSource.externalSource === undefined ? {} : { externalSource: options.ownedSource.externalSource }),
      },
    }),
  });

  const sourceDocument = options.sourceDocument ?? compiledDocument;
  await writeFile(deckSpecPath, `${JSON.stringify(sourceDocument, null, 2)}\n`, "utf8");

  const candidates: Array<Omit<PresentationRunArtifact, "bytes">> = [
    {
      kind: "pptx",
      path: rendered.outputPath,
      mediaType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    },
    ...(rendered.previewPath === undefined ? [] : [{
      kind: "html" as const,
      path: rendered.previewPath,
      mediaType: "text/html; charset=utf-8",
    }]),
    ...(rendered.manifestPath === undefined ? [] : [{
      kind: "manifest" as const,
      path: rendered.manifestPath,
      mediaType: "application/json; charset=utf-8",
    }]),
    ...(rendered.diagnosticsPath === undefined ? [] : [{
      kind: "diagnostics" as const,
      path: rendered.diagnosticsPath,
      mediaType: "application/json; charset=utf-8",
    }]),
    ...(rendered.layoutSnapshotPath === undefined ? [] : [{
      kind: "layout" as const,
      path: rendered.layoutSnapshotPath,
      mediaType: "application/json; charset=utf-8",
    }]),
    {
      kind: "deckspec",
      path: deckSpecPath,
      mediaType: "application/vnd.pptx-ui.deckspec+json; charset=utf-8",
    },
  ];

  const artifacts = await Promise.all(candidates.map(async (artifact) => ({
    ...artifact,
    bytes: (await stat(artifact.path)).size,
  })));

  if (artifacts.some((artifact) => {
    const pathFromRun = relative(outputDirectory, artifact.path);
    return pathFromRun === "" || pathFromRun === ".." || pathFromRun.startsWith("../") || pathFromRun.startsWith("..\\") || isAbsolute(pathFromRun);
  })) {
    throw new Error("renderPresentationRun produced an artifact outside its run directory.");
  }

  return {
    compile: rendered.compile,
    sourceRevision: sourceDocument.provenance.revision,
    compiledRevision: rendered.compile.deck.sourceRevision,
    artifacts,
  };
}

export type OwnedPptxReadResult =
  | Readonly<{
    status: "owned";
    document: DeckSpec;
    metadata: Readonly<{
      schemaVersion: 1;
      revision: string;
      payloadSha256: string;
      target: import("@pptx-ui/core").StudioTarget;
      targetComposerVersion: number;
      patterns: readonly OwnedSourcePatternVersion[];
      generator: Readonly<{ package: string; version: string }>;
      externalSource?: string;
    }>;
  }>
  | Readonly<{ status: "no-source" }>
  | Readonly<{ status: "invalid"; code: OwnedPptxInvalidCode | "DECKSPEC_REVISION_MISMATCH"; message: string }>;

export type OwnedPptxInput = Uint8Array | ArrayBuffer | Readonly<{ arrayBuffer(): Promise<ArrayBuffer> }>;

async function ownedPptxBytes(input: OwnedPptxInput): Promise<Uint8Array> {
  if (input instanceof Uint8Array) return input;
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  return new Uint8Array(await input.arrayBuffer());
}

/**
 * Recovers only the authenticated-by-hash semantic payload carried by a PPTX
 * UI-owned file. It never reconstructs DeckSpec from native OOXML objects.
 */
export async function readOwnedPptx(
  input: OwnedPptxInput,
  limits: OwnedPptxSafetyLimits = {},
): Promise<OwnedPptxReadResult> {
  const packaged = await readOwnedSourcePackage(await ownedPptxBytes(input), limits);
  if (packaged.status !== "owned") return packaged;
  let document: DeckSpec;
  try {
    document = parseStudioCompileRequest({
      schemaVersion: 1,
      document: packaged.document,
      target: packaged.envelope.target,
      sourceRevision: packaged.envelope.revision,
    }).document;
  } catch {
    return Object.freeze({
      status: "invalid",
      code: "DECKSPEC_INVALID",
      message: "Owned PPTX DeckSpec graph or declared revision is invalid.",
    });
  }
  if (document.provenance.revision !== packaged.envelope.revision) {
    return Object.freeze({
      status: "invalid",
      code: "DECKSPEC_REVISION_MISMATCH",
      message: "Owned PPTX envelope revision does not match the embedded DeckSpec.",
    });
  }
  try {
    fromDeckSpec(document);
  } catch {
    return Object.freeze({
      status: "invalid",
      code: "DECKSPEC_REVISION_MISMATCH",
      message: "Owned PPTX DeckSpec semantic revision verification failed.",
    });
  }
  return Object.freeze({
    status: "owned",
    document,
    metadata: Object.freeze({
      schemaVersion: packaged.envelope.schemaVersion,
      revision: packaged.envelope.revision,
      payloadSha256: packaged.envelope.payloadSha256,
      target: packaged.envelope.target,
      targetComposerVersion: packaged.envelope.targetComposerVersion,
      patterns: packaged.envelope.patterns,
      generator: packaged.envelope.generator,
      ...(packaged.envelope.externalSource === undefined ? {} : { externalSource: packaged.envelope.externalSource }),
    }),
  });
}
