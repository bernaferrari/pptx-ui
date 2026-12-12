import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import {
  revealFrames,
  slideAccessibility,
  type DeckSpec,
  type LayoutDeck,
  type LayoutNode,
  type RenderArtifact,
} from "@pptx-ui/core";
import { drawPresentation, strokedLineIds, PPTX_MEDIA_TYPE } from "./drawing.js";
export { PPTX_MEDIA_TYPE } from "./drawing.js";
import { imageSourceOptionsFor, prepareImage } from "./assets.js";
import type { RemoteImagePolicy } from "@pptx-ui/core/image-files";
import { serializeGeneratedPackage } from "./generated-package.js";
import {
  OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION,
  embedDeckSpecInPptx,
  type OwnedSourceEnvelope,
  type OwnedSourceMetadata,
} from "./owned-source.js";

export interface EmbeddedPptxSourceOptions extends OwnedSourceMetadata {
  /** Canonical source document. This must not be the target-derived compile document. */
  readonly document: DeckSpec;
}

export interface RenderPptxOptions {
  outputPath: string;
  cwd?: string;
  /** Hosts `https:` images may be downloaded from. Without it, remote images fail the export. */
  remoteImages?: RemoteImagePolicy;
  compression?: boolean;
  writeManifest?: boolean;
  /** Explicitly opt in to a PPTX UI-owned, recoverable source package. */
  embeddedSource?: EmbeddedPptxSourceOptions;
}

export interface ConvertedAsset {
  readonly nodeId: string;
  readonly source: string;
  readonly mediaType: string;
}

export interface PptxRenderResult {
  readonly artifacts: readonly RenderArtifact[];
  readonly convertedAssets: readonly ConvertedAsset[];
  readonly manifestPath?: string;
  readonly embeddedSource?: Readonly<{
    schemaVersion: typeof OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION;
    revision: string;
    payloadSha256: string;
  }>;
}

export type PptxBytesOptions = Pick<RenderPptxOptions, "cwd" | "remoteImages" | "compression" | "embeddedSource">;
export interface PptxBytesResult extends Pick<PptxRenderResult, "convertedAssets" | "embeddedSource"> {
  readonly bytes: Uint8Array<ArrayBuffer>;
  readonly mediaType: typeof PPTX_MEDIA_TYPE;
}

export async function renderPptxBytes(deck: LayoutDeck, options: PptxBytesOptions = {}): Promise<PptxBytesResult> {
  deck = deck.compatibility === "native" ? deck : revealFrames(deck);
  const cwd = resolve(options.cwd ?? process.cwd());
  const sourceOptions = imageSourceOptionsFor(deck, options.remoteImages);
  const drawn = await drawPresentation(deck, (src, mode, profile) =>
    prepareImage(src, mode, profile, cwd, sourceOptions(src)),
  );
  let bytes = drawn.bytes;
  const { convertedAssets, marker } = drawn;
  let embeddedEnvelope: OwnedSourceEnvelope | undefined;
  if (options.embeddedSource !== undefined) {
    const { document, ...metadata } = options.embeddedSource;
    const embedded = await embedDeckSpecInPptx(bytes, document, metadata);
    bytes = embedded.bytes;
    embeddedEnvelope = embedded.envelope;
  }
  return {
    mediaType: PPTX_MEDIA_TYPE,
    bytes: await serializeGeneratedPackage(
      bytes,
      options.compression ?? true,
      strokedLineIds(deck),
      marker,
      deck.slides,
      async (svg) => {
        let sharp: (typeof import("sharp"))["default"];
        try {
          ({ default: sharp } = await import("sharp"));
        } catch (error) {
          throw new Error(
            'Rasterizing native SVG fallback PNGs requires the optional "sharp" dependency. Install "sharp" or embed PNG/JPEG images.',
            { cause: error },
          );
        }
        return sharp(svg)
          .resize({ width: 1920, height: 1080, fit: "inside", withoutEnlargement: true })
          .png()
          .toBuffer();
      },
    ),
    convertedAssets,
    ...(embeddedEnvelope === undefined
      ? {}
      : {
          embeddedSource: Object.freeze({
            schemaVersion: embeddedEnvelope.schemaVersion,
            revision: embeddedEnvelope.revision,
            payloadSha256: embeddedEnvelope.payloadSha256,
          }),
        }),
  };
}

export async function renderPptx(deck: LayoutDeck, options: RenderPptxOptions): Promise<PptxRenderResult> {
  const outputPath = resolve(options.outputPath);
  await mkdir(dirname(outputPath), { recursive: true });
  const { bytes, convertedAssets, embeddedSource } = await renderPptxBytes(deck, options);
  await writeFile(outputPath, bytes);
  const artifacts: RenderArtifact[] = [{ path: outputPath, mediaType: PPTX_MEDIA_TYPE }];

  let manifestPath: string | undefined;
  if (options.writeManifest !== false) {
    manifestPath = outputPath.replace(/\.pptx$/iu, "") + ".manifest.json";
    const manifest = {
      format: "pptx-ui-manifest/v0.1",
      deckId: deck.id,
      sourceRevision: deck.sourceRevision,
      ...(embeddedSource === undefined
        ? {}
        : {
            embeddedSource: true,
            embeddedSourceSchemaVersion: embeddedSource.schemaVersion,
            embeddedSourceRevision: embeddedSource.revision,
            embeddedSourcePayloadSha256: embeddedSource.payloadSha256,
          }),
      compatibility: deck.compatibility,
      size: deck.size,
      convertedAssets,
      rendererConformance: {
        matrix: "pptx-ui-renderer-conformance/v1",
        sourceOfTruth: "LayoutDeck",
      },
      slides: (deck.compatibility === "native" ? deck : revealFrames(deck)).slides.map((slide) => ({
        id: slide.id,
        ...(slide.title === undefined ? {} : { title: slide.title }),
        ...(slide.section === undefined ? {} : { section: slide.section }),
        hidden: slide.hidden,
        ...(slide.reveals ? { reveals: slide.reveals } : {}),
        hasNotes: Boolean(slide.notes),
        // Ids only: manifests never copy deck text.
        accessibility: (({ slideId: _slideId, title: _title, ...rest }) => rest)(slideAccessibility(slide)),
        ...previewFidelity(slide.hidden || slide.notes ? ["native-slide-state"] : []),
        nodes: flattenManifestNodes(slide.nodes),
      })),
    };
    await writeFile(manifestPath, `${JSON.stringify(manifest, null, 2)}\n`, "utf8");
    artifacts.push({ path: manifestPath, mediaType: "application/json" });
  }

  return {
    artifacts,
    convertedAssets,
    ...(manifestPath === undefined ? {} : { manifestPath }),
    ...(embeddedSource === undefined ? {} : { embeddedSource }),
  };
}

type PreviewFidelity = {
  previewFidelity: "preview-equivalent" | "native-approximate";
  previewApproximations?: string[];
};

function previewFidelity(reasons: string[]): PreviewFidelity {
  return reasons.length === 0
    ? { previewFidelity: "preview-equivalent" }
    : { previewFidelity: "native-approximate", previewApproximations: reasons };
}

function nodeApproximationReasons(node: LayoutNode): string[] {
  const reasons: string[] = [];
  const groupOpacity = node.children.length ? (node.style.opacity ?? 1) : 1;
  if ((node.style.borderRadius ?? 0) > 0 || node.style.shadow || (groupOpacity > 0 && groupOpacity < 1))
    reasons.push("surface-effects");
  if (node.text) reasons.push("viewer-text-metrics");
  if (node.image) reasons.push("image-fit");
  if (node.table) reasons.push("native-table");
  if (node.chart) reasons.push("native-chart");
  return reasons;
}

type ManifestNode = {
  id: string;
  type: string;
  role?: string;
  frame: LayoutNode["frame"];
} & PreviewFidelity;

function flattenManifestNodes(nodes: readonly LayoutNode[]): ManifestNode[] {
  const result: ManifestNode[] = [];
  for (const node of nodes) {
    result.push({
      id: node.id,
      type: node.type,
      ...(node.role ? { role: node.role } : {}),
      frame: node.frame,
      ...previewFidelity(nodeApproximationReasons(node)),
    });
    result.push(...flattenManifestNodes(node.children));
  }
  return result;
}
