import { normalizeHexColor } from "./color.js";
import type { Theme, TokenRef } from "./types.js";

export function token<const Path extends string>(path: Path): TokenRef<Path> {
  return Object.freeze({ kind: "token", path });
}

export function isTokenRef(value: unknown): value is TokenRef {
  return (
    typeof value === "object" &&
    value !== null &&
    (value as { kind?: unknown }).kind === "token" &&
    typeof (value as { path?: unknown }).path === "string"
  );
}

export function resolveToken(theme: Theme, value: unknown): unknown {
  if (!isTokenRef(value)) return value;

  const parts = value.path.split(".");
  let current: unknown = theme;
  for (const part of parts) {
    if (typeof current !== "object" || current === null || !Object.hasOwn(current, part)) {
      throw new Error(`Unknown theme token: ${value.path}`);
    }
    current = (current as Record<string, unknown>)[part];
  }
  return current;
}

export function resolveStringToken(theme: Theme, value: unknown, fallback: string): string {
  const resolved = resolveToken(theme, value);
  return typeof resolved === "string" ? resolved : fallback;
}

/** Hex literals take precedence. An unprefixed theme color name resolves in the current scope. */
export function resolveColorToken(theme: Theme, value: unknown, fallback: string): string {
  const color = resolveStringToken(theme, value, fallback);
  const literal = /^#?(?:[\da-f]{3}|[\da-f]{6})$/iu.test(color.trim());
  if (!literal && typeof value === "string" && Object.hasOwn(theme.colors, value)) {
    return normalizeHexColor(theme.colors[value]!);
  }
  if (literal) return normalizeHexColor(color);
  throw new Error(
    `Unknown presentation color ${JSON.stringify(color)}. Use a hex color or a color defined in the deck theme.`,
  );
}

export function resolveNumberToken(theme: Theme, value: unknown, fallback: number): number {
  const resolved = resolveToken(theme, value);
  return typeof resolved === "number" && Number.isFinite(resolved) ? resolved : fallback;
}
