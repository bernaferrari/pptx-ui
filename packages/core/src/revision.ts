import type { RawElement } from "./types.js";

function stableValue(value: unknown, seen: Set<object>): string {
  if (value === null) return "null";
  if (value === undefined) return "undefined";
  if (typeof value === "string") return JSON.stringify(value);
  if (typeof value === "number" || typeof value === "boolean") return String(value);
  if (typeof value === "symbol") return JSON.stringify(String(value));
  if (typeof value === "function") return JSON.stringify(`[function:${value.name || "anonymous"}]`);
  if (Array.isArray(value)) return `[${value.map((item) => stableValue(item, seen)).join(",")}]`;
  if (typeof value === "object") {
    if (seen.has(value)) throw new Error("Cannot compute a deck revision for a cyclic value.");
    seen.add(value);
    const object = value as Record<string, unknown>;
    const semanticElement = object.$$typeof === Symbol.for("pptx-ui.element");
    const serialized = `{${Object.keys(object)
      .filter((key) => key !== "$$typeof" && !(semanticElement && (key === "source" || key === "invocation")))
      .sort()
      .map((key) => `${JSON.stringify(key)}:${stableValue(object[key], seen)}`)
      .join(",")}}`;
    seen.delete(value);
    return serialized;
  }
  return JSON.stringify(String(value));
}

/**
 * A compact deterministic revision suitable for optimistic concurrency. This is
 * not a cryptographic signature; callers that need signatures should sign the
 * patch envelope separately. Authored source and component-invocation metadata
 * are deliberately excluded: moving source files is not a semantic deck edit.
 */
export function computeDeckRevision(root: RawElement): string {
  const input = stableValue(root, new Set<object>());
  let hash = 0xcbf29ce484222325n;
  const prime = 0x100000001b3n;
  const mask = 0xffffffffffffffffn;
  const bytes = new TextEncoder().encode(input);
  for (const byte of bytes) {
    hash ^= BigInt(byte);
    hash = (hash * prime) & mask;
  }
  return `fnv1a64:${hash.toString(16).padStart(16, "0")}`;
}
