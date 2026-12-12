import type { StudioArtifactDescriptor, StudioArtifactKind } from "pptx-ui/studio-protocol";
import type { StudioClient } from "./client";

export const artifactLabels: Readonly<Record<StudioArtifactKind, string>> = Object.freeze({
  pptx: "Native editable PowerPoint",
  deckspec: "DeckSpec JSON — lossless",
  html: "HTML preview",
  manifest: "Run manifest",
  diagnostics: "Diagnostics JSON",
  layout: "Layout JSON",
});

const suffixes: Readonly<Record<StudioArtifactKind, string>> = Object.freeze({
  pptx: ".pptx",
  deckspec: ".pptx-ui.json",
  html: "-preview.html",
  manifest: ".manifest.json",
  diagnostics: ".diagnostics.json",
  layout: ".layout.json",
});

export function safeArtifactBaseName(value: string): string {
  const normalized = value
    .normalize("NFKD")
    .replace(/[^A-Za-z0-9_-]+/gu, "-")
    .replace(/^-+|-+$/gu, "")
    .slice(0, 80);
  return normalized || "presentation";
}

export function artifactFilename(kind: StudioArtifactKind, baseName: string): string {
  return `${safeArtifactBaseName(baseName)}${suffixes[kind]}`;
}

export function formatArtifactBytes(bytes: number | undefined): string {
  if (bytes === undefined) return "Size available after download";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(bytes < 10 * 1024 ? 1 : 0)} KiB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MiB`;
}

function readBlob(blob: Blob, mode: "array-buffer" | "text"): Promise<ArrayBuffer | string> {
  if (mode === "text" && typeof blob.text === "function") return blob.text();
  if (mode === "array-buffer" && typeof blob.arrayBuffer === "function") return blob.arrayBuffer();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => resolve(reader.result as ArrayBuffer | string), { once: true });
    reader.addEventListener("error", () => reject(reader.error ?? new Error("Artifact could not be read.")), {
      once: true,
    });
    if (mode === "text") reader.readAsText(blob);
    else reader.readAsArrayBuffer(blob);
  });
}

export async function validateArtifactBlob(kind: StudioArtifactKind, blob: Blob): Promise<void> {
  if (blob.size === 0) throw new Error(`${artifactLabels[kind]} is empty.`);
  if (kind === "pptx") {
    const signature = new Uint8Array((await readBlob(blob.slice(0, 2), "array-buffer")) as ArrayBuffer);
    if (signature[0] !== 0x50 || signature[1] !== 0x4b)
      throw new Error("PowerPoint artifact is not a valid ZIP package.");
    return;
  }
  const text = (await readBlob(blob, "text")) as string;
  if (kind === "html") {
    const normalized = text.trimStart().toLowerCase();
    if (!normalized.startsWith("<!doctype html") && !normalized.startsWith("<html"))
      throw new Error("HTML preview artifact is invalid.");
    return;
  }
  try {
    JSON.parse(text);
  } catch {
    throw new Error(`${artifactLabels[kind]} is not valid JSON.`);
  }
}

export async function downloadStudioArtifact(input: {
  readonly client: StudioClient;
  readonly descriptor: StudioArtifactDescriptor;
  readonly baseName: string;
  readonly document?: Document;
  readonly url?: Pick<typeof URL, "createObjectURL" | "revokeObjectURL">;
}): Promise<string> {
  const blob = await input.client.artifact(input.descriptor);
  await validateArtifactBlob(input.descriptor.kind, blob);
  const documentValue = input.document ?? globalThis.document;
  const url = input.url ?? URL;
  const objectUrl = url.createObjectURL(blob);
  try {
    const anchor = documentValue.createElement("a");
    anchor.href = objectUrl;
    anchor.download = artifactFilename(input.descriptor.kind, input.baseName);
    anchor.rel = "noopener";
    anchor.click();
    return anchor.download;
  } finally {
    globalThis.setTimeout(() => url.revokeObjectURL(objectUrl), 0);
  }
}
