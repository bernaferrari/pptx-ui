import type { SourceLocation } from "@pptx-ui/core";

function normalizeSlashes(value: string): string {
  return value.replaceAll("\\", "/");
}

function safeSourceFile(file: string): string {
  const normalized = normalizeSlashes(file).replace(/^file:\/\//u, "");
  const cwd = normalizeSlashes(
    typeof process !== "undefined" && typeof process.cwd === "function" ? process.cwd() : "",
  ).replace(/\/+$/u, "");
  const absolute = normalized.startsWith("/") || /^[A-Za-z]:\//u.test(normalized);
  if (absolute) {
    const cwdPrefix = `${cwd}/`;
    if (cwd && normalized.startsWith(cwdPrefix)) return normalized.slice(cwdPrefix.length);
    return normalized.split("/").filter(Boolean).at(-1) ?? "source.tsx";
  }
  const withoutDot = normalized.replace(/^\.\//u, "");
  if (withoutDot === ".." || withoutDot.startsWith("../") || withoutDot.includes("/../")) {
    return (
      withoutDot
        .split("/")
        .filter((part) => part !== "..")
        .at(-1) ?? "source.tsx"
    );
  }
  return withoutDot || "source.tsx";
}

export function sanitizeReactSource(source: SourceLocation | undefined): SourceLocation | undefined {
  if (!source) return undefined;
  return { ...source, ...(source.file === undefined ? {} : { file: safeSourceFile(source.file) }) };
}
