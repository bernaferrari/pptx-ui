import { type DeckSpec } from "@pptx-ui/core";
import { parseStudioCompileRequest } from "pptx-ui/studio-protocol";

export function serializeDeckSpec(document: DeckSpec): string {
  return JSON.stringify(document, null, 2);
}

export function parseDeckSpec(serialized: string): DeckSpec {
  let value: unknown;
  try {
    value = JSON.parse(serialized) as unknown;
  } catch {
    throw new Error("DeckSpec JSON is invalid.");
  }
  if (typeof value !== "object" || value === null || Array.isArray(value))
    throw new Error("DeckSpec JSON must contain an object.");
  const revision = Reflect.get(value, "provenance");
  const sourceRevision =
    typeof revision === "object" && revision !== null ? Reflect.get(revision, "revision") : undefined;
  if (typeof sourceRevision !== "string") throw new Error("DeckSpec provenance revision is missing.");
  return parseStudioCompileRequest({ schemaVersion: 1, document: value, target: "wide", sourceRevision }).document;
}
