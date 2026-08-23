export type ClassValue =
  | string
  | number
  | false
  | null
  | undefined
  | readonly ClassValue[]
  | Readonly<Record<string, boolean | null | undefined>>;

function append(value: ClassValue, output: string[]): void {
  if (!value) return;
  if (typeof value === "string" || typeof value === "number") {
    const normalized = String(value).trim();
    if (normalized) output.push(normalized);
    return;
  }
  if (Array.isArray(value)) {
    for (const item of value) append(item, output);
    return;
  }
  for (const [className, enabled] of Object.entries(value)) {
    if (enabled) output.push(className);
  }
}

/** Small zero-dependency class-name combiner for source-owned slide components. */
export function cn(...values: readonly ClassValue[]): string {
  const output: string[] = [];
  for (const value of values) append(value, output);
  return output.join(" ");
}
