import { constants } from "node:fs";
import { access, lstat, mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { delimiter, dirname, isAbsolute, join, resolve } from "node:path";

export interface AgentSetupOptions {
  /** Include AGENTS.md and CLAUDE.md. The default when no target is specified. */
  agents?: boolean;
  /** Include the portable skill in .agents/skills/pptx-ui. */
  skill?: boolean;
  remove?: boolean;
  dryRun?: boolean;
  /** Explicitly target the current user's home instead of the project. */
  user?: boolean;
}

export interface AgentSetupResult {
  root: string;
  version: string;
  dryRun: boolean;
  files: { path: string; action: "create" | "update" | "remove" | "unchanged" }[];
}

export interface DoctorCheck {
  id: string;
  status: "ok" | "warning" | "error";
  message: string;
  fix?: string;
}

export interface DoctorResult {
  root: string;
  version: string;
  ok: boolean;
  checks: DoctorCheck[];
}

const skillPath = ".agents/skills/pptx-ui/SKILL.md";
const instructions = ["AGENTS.md", "CLAUDE.md"];
const skillHeader = `---
name: pptx-ui
description: Author, edit, lint and export editable PowerPoint presentations in a PPTX UI project.
---

`;
const end = "<!-- pptx-ui:end -->";

async function version(): Promise<string> {
  return JSON.parse(await readFile(new URL("../package.json", import.meta.url), "utf8")).version;
}

async function readOptional(path: string): Promise<string | undefined> {
  try {
    return await readFile(path, "utf8");
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return undefined;
    throw error;
  }
}

// Refuse indirect destinations, including a linked .agents parent. A failed
// preflight must not leave the other instruction files partially updated.
async function currentFile(root: string, file: string): Promise<string | undefined> {
  let path = root;
  const target = resolve(root, file);
  for (const segment of file.split("/")) {
    path = join(path, segment);
    const info = await lstat(path).catch((error: NodeJS.ErrnoException) => {
      if (error.code === "ENOENT") return undefined;
      throw error;
    });
    if (!info) return undefined;
    if (info.isSymbolicLink() || (path === target ? !info.isFile() : !info.isDirectory())) {
      throw new Error(`Expected a regular project path at ${path}. Resolve links or conflicting files before setup.`);
    }
  }
  return readFile(target, "utf8");
}

interface Manifest {
  packageManager?: string;
  dependencies?: Record<string, string>;
  devDependencies?: Record<string, string>;
}

async function project(root: string): Promise<Manifest | undefined> {
  const text = await currentFile(root, "package.json");
  if (text === undefined) return undefined;
  try {
    const data = JSON.parse(text);
    if (data && typeof data === "object" && !Array.isArray(data)) return data;
  } catch {
    /* Report malformed manifests without printing their contents. */
  }
  throw new Error("Invalid project package.json.");
}

function usesPnpm(manifest: Manifest | undefined): boolean {
  return (
    (typeof manifest?.packageManager === "string" && manifest.packageManager.startsWith("pnpm@")) ||
    Object.values({ ...manifest?.dependencies, ...manifest?.devDependencies }).some(
      (value) => typeof value === "string" && value.startsWith("workspace:"),
    )
  );
}

async function guide(pnpm: boolean, release: string) {
  const source = (await readFile(new URL("../templates/AGENTS.md", import.meta.url), "utf8")).replaceAll("\r\n", "\n");
  return `<!-- create-pptx-ui@${release} -->\n${(pnpm ? source.replaceAll("npm exec --", "pnpm exec") : source).trim()}`;
}

// Remember whether setup inserted a line break, so removal restores even a
// one-line user file without a trailing newline. Never trim the user's text.
function edit(file: string, existing: string | undefined, body: string, remove: boolean): string | undefined {
  const text = existing ?? "";
  const eol = text.includes("\r\n") ? "\r\n" : "\n";
  const header = file === skillPath ? skillHeader.replaceAll("\n", eol) : "";
  const starts = [...text.matchAll(/^<!-- pptx-ui:begin (new|empty|joined|appended) -->\r?$/gmu)];
  const ends = [...text.matchAll(/^<!-- pptx-ui:end -->\r?$/gmu)];
  const start = starts[0],
    finish = ends[0];
  const block = (mode: string) => [`<!-- pptx-ui:begin ${mode} -->`, body.replaceAll("\n", eol), end].join(eol);
  if (!start && !finish && !text.includes("<!-- pptx-ui:begin") && !text.includes(end)) {
    if (remove) return existing;
    const mode = existing === undefined ? "new" : text === "" ? "empty" : text.endsWith("\n") ? "appended" : "joined";
    if (header && text && !/^---\r?\n[\s\S]*?\r?\n---(?:\r?\n|$)/u.test(text))
      throw new Error(
        `${file} needs YAML front matter. Preserve your skill by adding a name and description before setup.`,
      );
    return (text || header) + (mode === "joined" ? eol : "") + block(mode) + eol;
  }
  if (!start || !finish || starts.length !== 1 || ends.length !== 1 || finish.index < start.index)
    throw new Error(`Malformed PPTX UI markers in ${file}. Keep one matching begin/end pair before running setup.`);
  const mode = start[1]!;
  const before = text.slice(0, start.index);
  const after = text.slice(finish.index + end.length);
  if (!remove) return before + block(mode) + after;
  const suffix = after.replace(/^\r?\n/u, "");
  // Keep separate paragraphs if the author added notes below our block.
  const prefix = mode === "joined" && !suffix ? before.replace(/\r?\n$/u, "") : before;
  if (prefix === header && !suffix && (mode === "new" || mode === "empty")) return mode === "new" ? undefined : "";
  return prefix + suffix;
}

export async function scaffoldInstructions(workspace: boolean): Promise<string> {
  return edit("AGENTS.md", undefined, await guide(workspace, await version()), false)!;
}

/** Plan every change first. An untouched managed block is never rewritten. */
export async function setupAgents(root: string, options: AgentSetupOptions = {}): Promise<AgentSetupResult> {
  const base = resolve(options.user === true ? homedir() : root);
  const release = await version();
  const files = [...((options.agents ?? !options.skill) ? instructions : []), ...(options.skill ? [skillPath] : [])];
  const body = options.remove ? "" : await guide(!options.user && usesPnpm(await project(base)), release);
  const result: AgentSetupResult = { root: base, version: release, dryRun: options.dryRun === true, files: [] };
  const changes = [];
  for (const file of files) {
    const path = resolve(base, file);
    const original = await currentFile(base, file);
    const next = edit(file, original, body, !!options.remove);
    const action =
      original === next ? "unchanged" : next === undefined ? "remove" : original === undefined ? "create" : "update";
    result.files.push({ path, action });
    if (action !== "unchanged") changes.push({ path, file, original, next });
  }
  if (!result.dryRun)
    for (const { path, file, original, next } of changes) {
      if ((await currentFile(base, file)) !== original)
        throw new Error(`${file} changed during setup. Review it and retry.`);
      if (next === undefined) await rm(path);
      else {
        await mkdir(dirname(path), { recursive: true });
        await writeFile(path, next, { flag: original === undefined ? "wx" : "w" });
      }
    }
  return result;
}

async function executable(names: string[]): Promise<boolean> {
  // Check for an installed program without executing it or loading deck code.
  for (const directory of (process.env.PATH ?? "").split(delimiter)) {
    if (!isAbsolute(directory)) continue;
    for (const name of names) {
      try {
        await access(join(directory, name), constants.X_OK);
        return true;
      } catch {
        /* Continue to the next candidate. */
      }
    }
  }
  return false;
}

async function packages(root: string, manifest: Manifest | undefined, release: string, checks: DoctorCheck[]) {
  const declared = { ...manifest?.devDependencies, ...manifest?.dependencies };
  const manager = usesPnpm(manifest) ? "pnpm" : "npm";
  const versions = new Set<string>();
  const reactVersions = new Set<string>();
  for (const name of ["pptx-ui", "@pptx-ui/cli", "react", "react-dom"]) {
    const range = declared[name];
    const id = `package:${name}`;
    if (typeof range !== "string" || !range) {
      checks.push({
        id,
        status: "error",
        message: `${name} is missing from package.json.`,
        fix: `${manager} ${manager === "pnpm" ? "add" : "install"} ${name}`,
      });
      continue;
    }
    let installed: string | undefined;
    try {
      const source = await readOptional(join(root, "node_modules", name, "package.json"));
      if (source) {
        const candidate = JSON.parse(source).version;
        if (typeof candidate === "string") installed = candidate;
      }
    } catch {
      /* Missing or unreadable installation is reported below. */
    }
    if (!installed) {
      checks.push({
        id,
        status: "error",
        message: `${name} (${range}) was declared but no local installation was found.`,
        fix: `${manager} install`,
      });
    } else {
      checks.push({ id, status: "ok", message: `${name} ${installed} (declared ${range}).` });
    }
    if ((name === "react" || name === "react-dom") && installed) reactVersions.add(installed);
    if (name.includes("pptx-ui")) {
      const pinned = /^[~^]?(\d+\.\d+\.\d+(?:-[\w.-]+)?)$/u.exec(range)?.[1];
      if (installed) versions.add(installed);
      if (pinned && (!installed || range === pinned)) versions.add(pinned);
    }
  }
  if (reactVersions.size > 1 || [...reactVersions].some((value) => !/^1[89]\./u.test(value))) {
    checks.push({
      id: "react-versions",
      status: "error",
      message: `React versions: ${[...reactVersions].join(", ")}.`,
      fix: "Use matching react and react-dom releases from React 18 or 19.",
    });
  }
  if (versions.size > 0) {
    const mismatch = versions.size > 1;
    const different = !versions.has(release);
    checks.push({
      id: "versions",
      status: mismatch ? "error" : different ? "warning" : "ok",
      message: `Project PPTX UI versions: ${[...versions].join(", ")}. Setup version: ${release}.`,
      ...(mismatch || different
        ? {
            fix: "Align pptx-ui and @pptx-ui/cli on the same release, reinstall, then run pptx-ui setup --agents --skill with the local CLI.",
          }
        : {}),
    });
  }
}

/** Read-only checks. Never import the project, its config, or the deck. */
export async function doctor(root: string, agentsOnly = false): Promise<DoctorResult> {
  const base = resolve(root);
  const checks: DoctorCheck[] = [];
  const release = await version();
  let manifest: Manifest | undefined;
  try {
    manifest = await project(base);
    if (manifest) checks.push({ id: "project", status: "ok", message: `Found package.json in ${base}.` });
    else
      checks.push({
        id: "project",
        status: "error",
        message: "No package.json in this directory.",
        fix: "Run from your deck project, or run pptx-ui init my-deck.",
      });
  } catch (error) {
    checks.push({
      id: "project",
      status: "error",
      message: String(error),
      fix: "Repair package.json before installing dependencies.",
    });
  }
  if (manifest) await packages(base, manifest, release, checks);
  const body = await guide(usesPnpm(manifest), release);
  for (const file of [...instructions, skillPath]) {
    const fix = `pptx-ui setup ${file === skillPath ? "--skill" : "--agents"}`;
    try {
      const source = await currentFile(base, file);
      const changed = source !== edit(file, source, body, false);
      checks.push({
        id: file,
        status: changed ? "warning" : "ok",
        message:
          source === undefined
            ? `${file} is not installed.`
            : changed
              ? `${file} has missing or stale PPTX UI instructions.`
              : `${file} is current.`,
        ...(changed ? { fix } : {}),
      });
    } catch (error) {
      checks.push({
        id: file,
        status: "error",
        message: String(error),
        fix: `Resolve the file conflict, then run ${fix}.`,
      });
    }
  }
  if (!agentsOnly) {
    const [major, minor] = process.versions.node.split(".").map(Number);
    const supported = major! > 22 || (major === 22 && minor! >= 15);
    checks.push({
      id: "node",
      status: supported ? "ok" : "error",
      message: `Node.js ${process.versions.node}.`,
      ...(supported ? {} : { fix: "Upgrade Node.js to 22.15 or newer." }),
    });
    const inspect = async (id: string, file: string) => {
      try {
        return await currentFile(base, file);
      } catch (error) {
        checks.push({ id, status: "error", message: String(error), fix: `Use a readable project file for ${file}.` });
        return null;
      }
    };
    const config = await inspect("typescript", "tsconfig.json");
    if (config !== null) {
      // TypeScript accepts comments and trailing commas. Inspect local options
      // without loading an extends target, plugin or arbitrary project code.
      let jsx: string | undefined;
      let invalid = false;
      if (config !== undefined) {
        try {
          const strip = (pattern: RegExp, text: string) =>
            text.replace(pattern, (match: string) => (match.startsWith('"') ? match : ""));
          const stringsAndComments = /"(?:\\.|[^"\\])*"|\/\/[^\r\n]*|\/\*[\s\S]*?\*\//gu;
          const stringsAndCommas = /"(?:\\.|[^"\\])*"|,(?=\s*[}\]])/gu;
          const json = strip(stringsAndCommas, strip(stringsAndComments, config.trim()));
          const options = JSON.parse(json);
          if (!options || typeof options !== "object" || Array.isArray(options)) invalid = true;
          else jsx = options.compilerOptions?.jsx;
        } catch {
          invalid = true;
        }
      }
      const valid = jsx === "react-jsx" || jsx === "react-jsxdev";
      checks.push({
        id: "typescript",
        status: invalid ? "error" : valid ? "ok" : "warning",
        message: invalid
          ? "Invalid tsconfig.json."
          : config === undefined
            ? "No tsconfig.json found."
            : `TypeScript JSX setting: ${jsx ?? "inherited or unspecified"}.`,
        ...(valid
          ? {}
          : {
              fix: invalid
                ? "Correct the JSON syntax in tsconfig.json."
                : 'For a standalone React deck set compilerOptions.jsx to "react-jsx" in tsconfig.json.',
            }),
      });
    }
    const entry = await inspect("entry", "deck.tsx");
    if (entry !== null)
      checks.push({
        id: "entry",
        status: entry?.trim() ? "ok" : "warning",
        message: entry?.trim() ? "Found deck.tsx." : "No default deck.tsx found.",
        ...(entry?.trim()
          ? {}
          : { fix: "Create deck.tsx or pass the entry explicitly, e.g. pptx-ui build slides.tsx." }),
      });
    const fonts = [
      ...new Set(
        Array.from(
          (entry ?? "").matchAll(/\bpath\s*:\s*["']([^"']+\.(?:otf|ttf|woff2?))["']/giu),
          (match) => match[1]!,
        ),
      ),
    ];
    for (const path of fonts) {
      const local = !isAbsolute(path) && !path.split(/[\\/]/u).includes("..");
      const file = local ? await lstat(resolve(base, path)).catch(() => undefined) : undefined;
      checks.push({
        id: `font:${path}`,
        status: file?.isFile() ? "ok" : "warning",
        message: file?.isFile() ? `Found font ${path}.` : `Could not verify local font ${path}.`,
        ...(!file?.isFile() ? { fix: "Check the registered font path or declare an available fallback." } : {}),
      });
    }
    const viewer = await executable(process.platform === "win32" ? ["soffice.exe"] : ["soffice", "libreoffice"]);
    checks.push({
      id: "libreoffice",
      status: viewer ? "ok" : "warning",
      message: viewer ? "LibreOffice is on PATH." : "LibreOffice was not found on PATH.",
      ...(viewer ? {} : { fix: "For optional local PDF checks, install LibreOffice and put soffice on PATH." }),
    });
  }
  return { root: base, version: release, checks, ok: !checks.some((check) => check.status === "error") };
}
