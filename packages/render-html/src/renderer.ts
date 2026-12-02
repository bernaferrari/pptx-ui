import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, extname, resolve } from "node:path";
import type { LayoutDeck, LayoutNode, RenderArtifact } from "@pptx-ui/core";
import { drawHtmlDocument, type RenderHtmlOptions } from "./drawing.js";
export * from "./drawing.js";
async function imageSource(node: LayoutNode, cwd: string, embed: boolean): Promise<string> {
  if (!node.image) return "";
  if (/^data:/iu.test(node.image.src) || /^https?:/iu.test(node.image.src) || !embed) return node.image.src;
  const path = resolve(cwd, node.image.src);
  const bytes = await readFile(path);
  const extension = extname(path).toLowerCase();
  const media =
    extension === ".svg"
      ? "image/svg+xml"
      : extension === ".jpg" || extension === ".jpeg"
        ? "image/jpeg"
        : extension === ".webp"
          ? "image/webp"
          : "image/png";
  return `data:${media};base64,${bytes.toString("base64")}`;
}

export async function renderHtmlDocument(deck: LayoutDeck, options: Omit<RenderHtmlOptions, "outputPath"> = {}) {
  return drawHtmlDocument(deck, options, (node) =>
    imageSource(node, resolve(options.cwd ?? process.cwd()), options.embedImages ?? true),
  );
}
export async function renderHtml(deck: LayoutDeck, options: RenderHtmlOptions): Promise<RenderArtifact> {
  const html = await renderHtmlDocument(deck, options);
  const outputPath = resolve(options.outputPath);
  await mkdir(dirname(outputPath), { recursive: true });
  await writeFile(outputPath, html, "utf8");
  return { path: outputPath, mediaType: "text/html" };
}
