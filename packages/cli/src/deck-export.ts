import { pathToFileURL } from "node:url";
import { fromDeckSpec, isDeckSpec, PPTX_UI_ELEMENT, type RawElement } from "@pptx-ui/core";

function isRawElement(value: unknown): value is RawElement {
  return typeof value === "object" && value !== null && (value as { $$typeof?: unknown }).$$typeof === PPTX_UI_ELEMENT;
}

export async function importDeckExport(absolute: string, cacheBust: string): Promise<RawElement> {
  const module = (await import(`${pathToFileURL(absolute).href}?pptx-ui=${cacheBust}`)) as Record<string, unknown>;
  const candidate = module.deck ?? module.default;
  if (isDeckSpec(candidate)) return fromDeckSpec(candidate);
  if (isRawElement(candidate)) return candidate;
  try {
    const { renderReactTree } = await import("@pptx-ui/node");
    return renderReactTree(candidate);
  } catch (error) {
    throw new Error(
      `Deck module ${absolute} must export a React or semantic PPTX UI <Deck>, or DeckSpec, as \`deck\` or default.`,
      { cause: error },
    );
  }
}
