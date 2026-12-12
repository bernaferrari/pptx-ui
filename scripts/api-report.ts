#!/usr/bin/env node
// Public API report for every published package.
//
//   node scripts/api-report.ts          # rewrite api/*.api.md
//   node scripts/api-report.ts --check  # fail when a report is stale
//
// For each subpath in a package's `exports` map, the report lists the stability
// tier from api/stability.json and every exported name with its declaration
// kind, read from the emitted `.d.ts` files. TypeScript 7 ships no JavaScript
// compiler API, so this follows `export` statements in tsc's declaration output,
// which is regular. A change to any public name shows up as a diff in review.
import { existsSync, readFileSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const apiDirectory = join(root, "api");
export const PUBLIC_PACKAGES = ["core", "react", "pptx-ui", "cli", "mcp", "create"] as const;
export const TIERS = ["stable", "experimental", "internal"] as const;
export type Tier = (typeof TIERS)[number];

interface PackageJson {
  readonly name: string;
  readonly bin?: string | Record<string, string>;
  readonly exports?: Record<string, string | Record<string, string>>;
}

function readJson<T>(path: string): T {
  return JSON.parse(readFileSync(path, "utf8")) as T;
}

/** Workspace package name to its directory, for resolving cross-package `export *`. */
const workspace = new Map<string, string>(
  PUBLIC_PACKAGES.map((directory) => {
    const path = join(root, "packages", directory);
    return [readJson<PackageJson>(join(path, "package.json")).name, path];
  }),
);

function typesFor(entry: string | Record<string, string> | undefined): string | undefined {
  if (entry === undefined) return undefined;
  if (typeof entry === "string") return entry.endsWith(".d.ts") ? entry : undefined;
  return entry.types;
}

/** Resolve a module specifier found inside a `.d.ts` to another `.d.ts`, or undefined for third-party modules. */
function resolveSpecifier(fromFile: string, specifier: string): string | undefined {
  if (specifier.startsWith(".")) {
    const base = resolve(dirname(fromFile), specifier);
    for (const candidate of [base.replace(/\.js$/u, ".d.ts"), `${base}.d.ts`, join(base, "index.d.ts")]) {
      if (existsSync(candidate)) return candidate;
    }
    return undefined;
  }
  const parts = specifier.split("/");
  const name = specifier.startsWith("@") ? parts.slice(0, 2).join("/") : parts[0]!;
  const directory = workspace.get(name);
  if (!directory) return undefined;
  const subpath = `.${specifier.slice(name.length)}`;
  const types = typesFor(readJson<PackageJson>(join(directory, "package.json")).exports?.[subpath]);
  return types ? join(directory, types) : undefined;
}

type Kind = "function" | "const" | "let" | "class" | "enum" | "namespace" | "interface" | "type" | "value";

/** Collect `name -> kind` for everything a declaration file exports. */
async function collectExports(file: string, seen = new Set<string>()): Promise<Map<string, Kind>> {
  const names = new Map<string, Kind>();
  if (seen.has(file)) return names;
  seen.add(file);
  const source = (await readFile(file, "utf8")).replace(/\/\*[\s\S]*?\*\//gu, "").replace(/^\s*\/\/.*$/gmu, "");
  const local = new Map<string, Kind>();
  const declaration =
    /^(export\s+)?(?:declare\s+)?(?:abstract\s+)?(function|const|let|class|enum|namespace|interface|type)\s+([A-Za-z_$][\w$]*)/gmu;
  for (const match of source.matchAll(declaration)) {
    const kind = match[2] as Kind;
    const name = match[3]!;
    if (!local.has(name) || kind !== "type") local.set(name, kind);
    if (match[1]) names.set(name, kind);
  }
  // Type-only imports, so `export { type X }` re-exports of imported names keep a kind.
  const imported = new Map<string, { from: string; name: string }>();
  for (const match of source.matchAll(/^import\s+(?:type\s+)?\{([^}]*)\}\s+from\s+"([^"]+)"/gmu)) {
    for (const part of match[1]!.split(",")) {
      const [original, alias] = part
        .replace(/^\s*type\s+/u, "")
        .trim()
        .split(/\s+as\s+/u);
      if (original) imported.set((alias ?? original).trim(), { from: match[2]!, name: original.trim() });
    }
  }
  for (const match of source.matchAll(/^export\s+(type\s+)?\*\s+(?:as\s+([\w$]+)\s+)?from\s+"([^"]+)"/gmu)) {
    if (match[2]) {
      names.set(match[2], match[1] ? "type" : "namespace");
      continue;
    }
    const target = resolveSpecifier(file, match[3]!);
    if (!target) {
      names.set(`* from ${match[3]}`, "value");
      continue;
    }
    for (const [name, kind] of await collectExports(target, seen)) {
      if (!names.has(name)) names.set(name, match[1] ? "type" : kind);
    }
  }
  for (const match of source.matchAll(/^export\s+(type\s+)?\{([^}]*)\}(?:\s+from\s+"([^"]+)")?/gmu)) {
    const target = match[3] ? resolveSpecifier(file, match[3]) : undefined;
    const targetNames = target ? await collectExports(target, new Set()) : undefined;
    for (const part of match[2]!.split(",")) {
      const typeOnly = Boolean(match[1]) || /^\s*type\s/u.test(part);
      const [original, alias] = part
        .replace(/^\s*type\s+/u, "")
        .trim()
        .split(/\s+as\s+/u);
      if (!original) continue;
      const exported = (alias ?? original).trim();
      let kind: Kind | undefined = targetNames?.get(original.trim()) ?? local.get(original.trim());
      if (!kind && !match[3]) {
        const origin = imported.get(original.trim());
        const from = origin ? resolveSpecifier(file, origin.from) : undefined;
        if (from && origin) kind = (await collectExports(from, new Set())).get(origin.name);
      }
      names.set(exported, typeOnly && kind !== "interface" ? "type" : (kind ?? "value"));
    }
  }
  if (/^export\s+default\b/mu.test(source)) names.set("default", "value");
  return names;
}

export async function buildReport(directory: string, tiers: Record<string, Tier>): Promise<string> {
  const manifest = readJson<PackageJson>(join(root, "packages", directory, "package.json"));
  const lines = [
    `# API report: ${manifest.name}`,
    "",
    "<!-- Generated by `node scripts/api-report.ts`. Do not edit. Review every change. -->",
    "",
  ];
  const bin =
    manifest.bin === undefined ? [] : typeof manifest.bin === "string" ? [manifest.name] : Object.keys(manifest.bin);
  if (bin.length) lines.push(`Binaries: ${bin.map((name) => `\`${name}\``).join(", ")}`, "");
  for (const [subpath, entry] of Object.entries(manifest.exports ?? {})) {
    const specifier = subpath === "." ? manifest.name : `${manifest.name}/${subpath.slice(2)}`;
    const types = typesFor(entry);
    const tier = tiers[subpath];
    lines.push(`## \`${specifier}\``, "", `Tier: ${tier ?? "**unclassified**"}`, "");
    if (!types) {
      lines.push("Asset file, no declarations.", "");
      continue;
    }
    const exports = await collectExports(join(root, "packages", directory, types));
    const sorted = [...exports].sort(([a], [b]) => a.localeCompare(b, "en"));
    lines.push("| Export | Kind |", "| --- | --- |", ...sorted.map(([name, kind]) => `| \`${name}\` | ${kind} |`), "");
  }
  return `${lines.join("\n").trimEnd()}\n`;
}

// Snapshot each workspace declaration once, including types used indirectly by
// stable APIs. Keep the compiler's spelling so reviewers can read the actual diff.
export async function stableDeclarations(stability: Record<string, Record<string, Tier>>): Promise<string> {
  const files = new Map<string, string>();
  async function visit(file: string): Promise<void> {
    const path = relative(root, file).replaceAll("\\", "/");
    if (files.has(path)) return;
    const source = (await readFile(file, "utf8"))
      .replaceAll("\r\n", "\n")
      .replace(/\/\*\*[\s\S]*?\*\//gu, "")
      .replace(/^\s*\/\/.*$/gmu, "")
      .replace(/^\s*\n/gmu, "")
      .trim();
    files.set(path, source);
    // Includes side-effect imports and inline import("...").Type references.
    for (const match of source.matchAll(/(?:\bfrom\s+|\bimport\s*\(?\s*)["']([^"']+)["']/gu)) {
      const target = resolveSpecifier(file, match[1]!);
      if (target) await visit(target);
    }
  }
  for (const [name, directory] of workspace) {
    const manifest = readJson<PackageJson>(join(directory, "package.json"));
    for (const [subpath, entry] of Object.entries(manifest.exports ?? {})) {
      const types = typesFor(entry);
      if (types && stability[name]?.[subpath] === "stable") await visit(join(directory, types));
    }
  }
  const lines = [
    "# Stable API declarations",
    "",
    "Generated by `pnpm api:report`. Review signature changes and their supporting types.",
    "",
  ];
  for (const path of [...files.keys()].sort()) {
    lines.push(`## \`${path}\``, "", "```ts", files.get(path)!, "```", "");
  }
  return lines.join("\n");
}

export function readStability(): Record<string, Record<string, Tier>> {
  return readJson<Record<string, Record<string, Tier>>>(join(apiDirectory, "stability.json"));
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const check = process.argv.includes("--check");
  const stability = readStability();
  const stale: string[] = [];
  await mkdir(apiDirectory, { recursive: true });
  async function record(path: string, report: string) {
    const current = existsSync(path) ? await readFile(path, "utf8") : "";
    if (current === report) return;
    if (check) stale.push(path);
    else await writeFile(path, report);
  }
  await record(join(apiDirectory, "stable-declarations.api.md"), await stableDeclarations(stability));
  for (const directory of PUBLIC_PACKAGES) {
    const name = readJson<PackageJson>(join(root, "packages", directory, "package.json")).name;
    const report = await buildReport(directory, stability[name] ?? {});
    const path = join(apiDirectory, `${name.replace(/^@/u, "").replace("/", "__")}.api.md`);
    await record(path, report);
  }
  if (stale.length) {
    console.error(`API reports are out of date:\n${stale.map((path) => `  ${path}`).join("\n")}`);
    console.error("Run `pnpm api:report` after `pnpm build` and review the diff.");
    process.exitCode = 1;
  } else {
    console.log(check ? "API reports are current." : `API reports written to ${apiDirectory}`);
  }
}
