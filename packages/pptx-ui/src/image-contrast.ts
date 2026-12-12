// Text-over-image contrast: find images that text is painted over, decode them
// with the host's decoder, and lint against their pixels. Shared by the Node
// and browser builds; each passes its own decoder.
import {
  formatDiagnostic,
  lintImageContrast,
  type CompileResult,
  type Diagnostic,
  type ImagePixels,
  type LayoutDeck,
  type LayoutNode,
} from "@pptx-ui/core";

export type ImageDecoder = (src: string) => Promise<ImagePixels | undefined>;

/** Image node ID → source, for every image that some text node is painted over. */
export function imagesUnderText(deck: LayoutDeck): Map<string, string> {
  const images = new Map<string, string>();
  for (const slide of deck.slides) {
    const painted: LayoutNode[] = [];
    const visit = (nodes: readonly LayoutNode[]) => {
      for (const node of nodes) {
        if (node.text) {
          for (const image of painted) {
            const a = image.frame;
            const b = node.frame;
            if (a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height)
              images.set(image.id, image.image!.src);
          }
        }
        if (node.image) painted.push(node);
        visit(node.children);
      }
    };
    visit(slide.nodes);
  }
  return images;
}

export async function imageContrastDiagnostics(deck: LayoutDeck, decode: ImageDecoder): Promise<Diagnostic[]> {
  const sources = imagesUnderText(deck);
  if (sources.size === 0) return [];
  const pixels = new Map<string, ImagePixels>();
  await Promise.all(
    [...sources].map(async ([id, src]) => {
      const decoded = await decode(src).catch(() => undefined);
      if (decoded) pixels.set(id, decoded);
    }),
  );
  return lintImageContrast(deck, pixels);
}

/** Add image-contrast findings, then apply `strict` over the full diagnostic list. */
export async function finishLint(
  result: CompileResult,
  options: { readonly lint: boolean; readonly strict: boolean },
  decode: ImageDecoder,
): Promise<CompileResult> {
  if (options.lint) result.diagnostics.push(...(await imageContrastDiagnostics(result.deck, decode)));
  if (options.strict) {
    const errors = result.diagnostics.filter((diagnostic) => diagnostic.severity === "error");
    if (errors.length > 0) {
      throw new Error(
        `PPTX UI compilation failed with ${errors.length} error(s):\n${errors.map((error) => formatDiagnostic(error)).join("\n")}`,
      );
    }
  }
  return result;
}

/** Browser decoder: draws the image into an OffscreenCanvas thumbnail. */
export async function decodeImageInBrowser(src: string, maxSide = 96): Promise<ImagePixels | undefined> {
  if (typeof createImageBitmap !== "function" || typeof OffscreenCanvas !== "function") return undefined;
  const response = await fetch(src);
  if (!response.ok) return undefined;
  const bitmap = await createImageBitmap(await response.blob());
  const scale = Math.min(1, maxSide / Math.max(bitmap.width, bitmap.height));
  const width = Math.max(1, Math.round(bitmap.width * scale));
  const height = Math.max(1, Math.round(bitmap.height * scale));
  const canvas = new OffscreenCanvas(width, height);
  const context = canvas.getContext("2d");
  if (!context) return undefined;
  context.drawImage(bitmap, 0, 0, width, height);
  bitmap.close();
  return { width, height, data: context.getImageData(0, 0, width, height).data };
}
