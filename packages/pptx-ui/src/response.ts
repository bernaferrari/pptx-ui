import type { ToPptxResponseOptions } from "./options.js";

/** Official OpenXML Presentation MIME type for `.pptx` files. */
export const PPTX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

function cleanFilename(filename: string | undefined): string {
  const base = (filename ?? "presentation.pptx")
    .replaceAll("\\", "/")
    .split("/")
    .at(-1)
    ?.replace(/[\x00-\x1f\x7f"<>|:*?\\]/gu, "_")
    .trim();
  if (!base) return "presentation.pptx";
  return base.toLowerCase().endsWith(".pptx") ? base : `${base}.pptx`;
}

function contentDispositionHeader(filename: string | undefined): string {
  const clean = cleanFilename(filename);
  const ascii = clean.replace(/[^\x20-\x7e]/gu, "_").replace(/^_+(?=\.pptx$)/iu, "presentation");
  if (ascii === clean) return `attachment; filename="${ascii}"`;
  return `attachment; filename="${ascii}"; filename*=UTF-8''${encodeURIComponent(clean)}`;
}

export function buildPptxResponse(bytes: Uint8Array<ArrayBuffer>, options: ToPptxResponseOptions = {}): Response {
  const headers = new Headers(options.headers);
  if (!headers.has("Content-Type")) headers.set("Content-Type", PPTX_MEDIA_TYPE);
  if (!headers.has("Content-Disposition")) {
    headers.set("Content-Disposition", contentDispositionHeader(options.filename));
  }
  if (!headers.has("Content-Length")) headers.set("Content-Length", String(bytes.byteLength));
  return new Response(bytes, { status: options.status ?? 200, headers });
}
