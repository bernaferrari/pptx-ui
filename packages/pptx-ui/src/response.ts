import type { ToPptxResponseOptions } from "./options.js";

/** Official OpenXML Presentation MIME type for `.pptx` files. */
export const PPTX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

function sanitizeFilename(filename: string | undefined): string {
  const base = (filename ?? "presentation.pptx")
    .replaceAll("\\", "/")
    .split("/")
    .at(-1)
    ?.replace(/[\r\n"<>|:*?\\]/gu, "_")
    .trim();
  if (!base) return "presentation.pptx";
  return base.toLowerCase().endsWith(".pptx") ? base : `${base}.pptx`;
}

export function buildPptxResponse(bytes: Uint8Array<ArrayBuffer>, options: ToPptxResponseOptions = {}): Response {
  const headers = new Headers(options.headers);
  if (!headers.has("Content-Type")) headers.set("Content-Type", PPTX_MEDIA_TYPE);
  if (!headers.has("Content-Disposition")) {
    headers.set("Content-Disposition", `attachment; filename="${sanitizeFilename(options.filename)}"`);
  }
  if (!headers.has("Content-Length")) headers.set("Content-Length", String(bytes.byteLength));
  return new Response(bytes, { status: options.status ?? 200, headers });
}
