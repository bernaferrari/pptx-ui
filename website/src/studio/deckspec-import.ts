import { fromDeckSpec, type DeckSpec } from "@pptx-ui/core";
import { type StudioTarget } from "pptx-ui/studio-protocol";
import { slides } from "./selectors";
import { parseDeckSpec } from "./serialization";

export const DECKSPEC_IMPORT_BYTES_LIMIT = 5 * 1024 * 1024;

export interface DeckSpecImportSummary {
  readonly fileName: string;
  readonly fileBytes: number;
  readonly document: DeckSpec;
  readonly slideCount: number;
  readonly nodeCount: number;
  readonly revision: string;
  readonly target: StudioTarget;
}

function validExtension(name: string): boolean {
  const lower = name.toLowerCase();
  return lower.endsWith(".json") || lower.endsWith(".pptx-ui.json");
}

function readFileText(file: File): Promise<string> {
  const text = Reflect.get(file, "text");
  if (typeof text === "function") return Promise.resolve(text.call(file) as Promise<string>);
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => resolve(String(reader.result ?? "")), { once: true });
    reader.addEventListener("error", () => reject(reader.error ?? new Error("DeckSpec file could not be read.")), {
      once: true,
    });
    reader.readAsText(file);
  });
}

export async function inspectDeckSpecFile(file: File, target: StudioTarget): Promise<DeckSpecImportSummary> {
  if (!validExtension(file.name)) throw new Error("Choose a .json or .pptx-ui.json DeckSpec file.");
  if (file.size === 0) throw new Error("DeckSpec file is empty.");
  if (file.size > DECKSPEC_IMPORT_BYTES_LIMIT) throw new Error("DeckSpec file exceeds the 5 MiB import limit.");
  const document = parseDeckSpec(await readFileText(file));
  fromDeckSpec(document);
  return Object.freeze({
    fileName: file.name,
    fileBytes: file.size,
    document,
    slideCount: slides(document).length,
    nodeCount: Object.keys(document.structure.nodes).length,
    revision: document.provenance.revision,
    target,
  });
}

export function importDraftName(fileName: string): string {
  return (
    fileName
      .replace(/\.pptx-ui\.json$/iu, "")
      .replace(/\.json$/iu, "")
      .trim() || "Imported DeckSpec"
  );
}
