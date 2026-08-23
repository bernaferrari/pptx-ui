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
    if (typeof current !== "object" || current === null || !(part in current)) {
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

export function resolveNumberToken(theme: Theme, value: unknown, fallback: number): number {
  const resolved = resolveToken(theme, value);
  return typeof resolved === "number" && Number.isFinite(resolved) ? resolved : fallback;
}
