import { toDeckSpec, type DeckSpec } from "./deckspec.js";
import { normalizeDeck } from "./normalize.js";
import { deserializeRawElement, type SerializedRawElement } from "./operations.js";

/** Create a validated DeckSpec from a JSON-safe tree supplied by any authoring adapter. */
export function createDeckSpec(tree: SerializedRawElement): DeckSpec {
  const root = deserializeRawElement(tree);
  normalizeDeck(root);
  return toDeckSpec(root);
}
