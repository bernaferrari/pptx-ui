// Node-only: write a deck and its sidecars to disk, and read the bundled guide.
import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import type { CompileResult } from "@pptx-ui/core";
import {
  compilePresentation,
  type LayoutSelection,
  type PresentationInput,
  type TextSelection,
} from "./export/index.js";
import { renderHtml } from "./render-html/index.js";
import { renderPptx, type EmbeddedPptxSourceOptions, type PptxRenderResult } from "./render-pptx/index.js";
import { createLayoutSnapshot } from "@pptx-ui/core";
import type { RemoteImagePolicy } from "@pptx-ui/core/image-files";

export { readGuide, type GuideTopic } from "./guide.js";

export interface RenderPresentationOptions {
  readonly outputPath: string;
  readonly previewPath?: string | false;
  readonly diagnosticsPath?: string | false;
  readonly layoutSnapshotPath?: string | false;
  readonly cwd?: string;
  /** Hosts `https:` images may be downloaded from. Without it, remote images fail the export. */
  readonly remoteImages?: RemoteImagePolicy;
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
    ...(options.remoteImages === undefined ? {} : { remoteImages: options.remoteImages }),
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

/**
 * Add text-over-image contrast findings to a result from `compile()` by
 * decoding the images under each text node (relative paths resolve against
 * `cwd`), then throw if `strict` and any error remains. `compilePresentation`
 * and `toPptx` already do this; call it when you run `compile()` yourself.
 */
export async function checkImageContrast(
  result: CompileResult,
  options: { readonly cwd?: string; readonly strict?: boolean; readonly remoteImages?: RemoteImagePolicy } = {},
): Promise<CompileResult> {
  const { finishLint } = await import("./image-contrast.js");
  const { imageSourceOptionsFor, readImagePixels } = await import("./render-pptx/assets.js");
  const sourceOptions = imageSourceOptionsFor(result.deck, options.remoteImages);
  return finishLint(result, { lint: true, strict: options.strict ?? false }, (src) =>
    readImagePixels(src, options.cwd, sourceOptions(src)),
  );
}
export * from "./deck-review.js";
