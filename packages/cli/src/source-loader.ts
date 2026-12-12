import { Worker } from "node:worker_threads";
import { deserializeRawElement, type SerializedRawElement } from "@pptx-ui/core";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, readFile, realpath, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, dirname, extname, isAbsolute, relative, resolve, sep } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { resolve as resolveImport } from "import-meta-resolve";
import { SyntaxKind, type Node } from "typescript/ast";
import {
  isCallExpression,
  isExportDeclaration,
  isImportDeclaration,
  isNoSubstitutionTemplateLiteral,
  isStringLiteral,
  isVariableDeclaration,
} from "typescript/ast/is";
import {
  API,
  DiagnosticCategory,
  flattenDiagnosticMessage,
  JsxEmit,
  ModuleKind,
  ModuleResolutionKind,
  ScriptTarget,
  type Diagnostic,
} from "typescript/sync";
import type { RawElement } from "@pptx-ui/core";
import { matchesImageMediaType } from "@pptx-ui/core/image-files";

const COMPILED_DECK_EXTENSIONS = new Set([".js", ".mjs", ".cjs"]);
/** `import logo from "./logo.png"` gives a `data:` URL that works as an `<Image src>` in every renderer. */
const IMAGE_MEDIA_TYPES = new Map([
  [".png", "image/png"],
  [".jpg", "image/jpeg"],
  [".jpeg", "image/jpeg"],
  [".gif", "image/gif"],
  [".svg", "image/svg+xml"],
  [".webp", "image/webp"],
  [".avif", "image/avif"],
]);
const MAX_IMPORTED_IMAGE_BYTES = 25 * 1024 * 1024;

function imageModule(bytes: Buffer, file: string, fileName: string): string {
  const mediaType = IMAGE_MEDIA_TYPES.get(extname(file).toLowerCase())!;
  if (bytes.byteLength > MAX_IMPORTED_IMAGE_BYTES)
    throw new Error(`${fileName} exceeds the ${MAX_IMPORTED_IMAGE_BYTES}-byte image limit.`);
  if (!matchesImageMediaType(bytes, mediaType)) throw new Error(`${fileName} is not a valid ${mediaType} file.`);
  return `export default ${JSON.stringify(`data:${mediaType};base64,${bytes.toString("base64")}`)};`;
}

function unbundledImportMessage(value: string, fileName: string): string {
  if (/\.(?:css|scss|sass|less)$/iu.test(value)) {
    return `${fileName} imports the stylesheet ${JSON.stringify(value)}. Slides are not styled with CSS: use style props or className inside <Tailwind>. To read a file as text, import it with "?raw".`;
  }
  return `Cannot bundle ${JSON.stringify(value)} imported by ${fileName}. Decks can import TypeScript, JavaScript, JSON, images (.png, .jpg, .gif, .svg, .webp, .avif) and "?raw" CSS text.`;
}
const SOURCE_DECK_EXTENSIONS = new Set([".ts", ".tsx", ".jsx"]);

export interface PreviewErrorDiagnostic {
  readonly message: string;
  readonly file?: string;
  readonly line?: number;
}

function transpileFailures(
  diagnostics: readonly Diagnostic[],
  fileName: string,
): { text: string; entries: PreviewErrorDiagnostic[] } {
  const entries: PreviewErrorDiagnostic[] = [];
  const lines: string[] = [];
  for (const diagnostic of diagnostics) {
    if (diagnostic.category !== DiagnosticCategory.Error) continue;
    const message = flattenDiagnosticMessage(diagnostic, "\n");
    let text: string;
    if (diagnostic.startPosition) {
      const { line, character } = diagnostic.startPosition;
      const located: PreviewErrorDiagnostic = { message, file: fileName, line: line + 1 };
      entries.push(located);
      text = `${fileName}:${line + 1}:${character + 1} ${message}`;
    } else {
      entries.push({ message, file: fileName });
      text = `${fileName}: ${message}`;
    }
    lines.push(text);
  }
  return { text: lines.join("\n"), entries };
}

const BUNDLED_DECK_EXTENSIONS = new Set([".ts", ".tsx", ".jsx", ".mjs", ".js"]);

function portableSourceFileName(absolute: string, projectRoot = process.cwd()): string {
  const relativePath = relative(resolve(projectRoot), absolute);
  const isInsideProject =
    relativePath.length > 0 &&
    relativePath !== ".." &&
    !relativePath.startsWith(`..${sep}`) &&
    !isAbsolute(relativePath);
  if (isInsideProject) return relativePath.split(sep).join("/");

  // A source file outside the working project may still be previewed, but its
  // host path must not become authored metadata or leak into portable output.
  const safeName = basename(absolute)
    .replace(/[\0-\x1f\x7f/\\]/gu, "-")
    .replace(/^([A-Za-z][A-Za-z0-9+.-]*):/u, "$1-");
  return safeName || "deck.tsx";
}

function transpileDeckSource(
  compiler: API,
  source: string,
  fileName: string,
  jsxImportSource: string,
): Pick<CompiledModule, "code" | "references"> {
  // The native emitter roots JSX debug filenames. A source digest lets us
  // identify its generated filename literal and restore the portable name.
  const compilerFile = `/__pptx_ui__/${digest(source)}${extname(fileName).toLowerCase()}`;
  const transpiled = compiler.transpileModule(source, {
    fileName: compilerFile,
    reportDiagnostics: true,
    compilerOptions: {
      module: ModuleKind.ESNext,
      target: ScriptTarget.ES2022,
      jsx: JsxEmit.ReactJSXDev,
      jsxImportSource,
      moduleResolution: ModuleResolutionKind.Bundler,
      esModuleInterop: true,
      isolatedModules: true,
      skipLibCheck: true,
      sourceMap: false,
    },
  });
  const failures = transpileFailures(transpiled.diagnostics ?? [], fileName);
  if (failures.text) {
    const error = new Error(failures.text) as Error & { diagnostics?: PreviewErrorDiagnostic[] };
    error.diagnostics = failures.entries;
    throw error;
  }
  return {
    code: transpiled.outputText,
    references: emittedReferences(compiler, transpiled.outputText, compilerFile, fileName),
  };
}

/** Replacements in emitted JS, after TypeScript has erased type-only imports. */
interface ModuleReference {
  readonly kind: "import" | "source-file";
  readonly value: string;
  readonly start: number;
  readonly end: number;
}

function emittedReferences(compiler: API, code: string, compilerFile: string, fileName: string): ModuleReference[] {
  using parsed = compiler.createSourceFile("deck.mjs", code);
  const file = parsed.sourceFile;
  const result: ModuleReference[] = [];
  function visit(node: Node): void {
    const specifier =
      isImportDeclaration(node) || isExportDeclaration(node)
        ? node.moduleSpecifier
        : isCallExpression(node) && node.expression.kind === SyntaxKind.ImportKeyword
          ? node.arguments[0]
          : undefined;
    if (specifier && (isStringLiteral(specifier) || isNoSubstitutionTemplateLiteral(specifier)))
      result.push({ kind: "import", value: specifier.text, start: specifier.getStart(file), end: specifier.end });
    if (
      isVariableDeclaration(node) &&
      node.initializer &&
      isStringLiteral(node.initializer) &&
      node.initializer.text === compilerFile
    ) {
      result.push({
        kind: "source-file",
        value: fileName,
        start: node.initializer.getStart(file),
        end: node.initializer.end,
      });
    }
    node.forEachChild(visit);
  }
  visit(file);
  return result;
}

async function findJsxImportSource(compiler: API, directory: string): Promise<string> {
  for (;;) {
    const path = resolve(directory, "tsconfig.json");
    const text = await readFile(path, "utf8").catch((error: NodeJS.ErrnoException) => {
      if (error.code !== "ENOENT" && error.code !== "ENOTDIR" && error.code !== "EISDIR") throw error;
    });
    if (text !== undefined) {
      const { config } = compiler.parseConfigFileTextToJson(path, text);
      if (config && typeof config === "object" && "compilerOptions" in config) {
        const options = config.compilerOptions;
        if (
          options &&
          typeof options === "object" &&
          "jsxImportSource" in options &&
          typeof options.jsxImportSource === "string"
        )
          return options.jsxImportSource;
      }
      break;
    }
    const parent = dirname(directory);
    if (parent === directory) break;
    directory = parent;
  }
  return "@pptx-ui/react";
}

function relativeImport(specifier: string): boolean {
  return specifier.startsWith("./") || specifier.startsWith("../");
}

async function relativeDependency(
  importer: string,
  specifier: string,
): Promise<{ authored: string; canonical: string } | undefined> {
  const path = resolve(dirname(importer), specifier.endsWith(".css?raw") ? specifier.slice(0, -4) : specifier);
  return resolveSourceFile(path);
}

const SOURCE_SUFFIXES = [".ts", ".tsx", ".js", ".jsx", ".mjs", ".json"];

/** Resolve a path the way a bundler does: exact file, `.js`→`.ts`, added extension, then a directory index. */
async function resolveSourceFile(path: string): Promise<{ authored: string; canonical: string } | undefined> {
  const extension = extname(path);
  const candidates = [
    ...(extension === ".js"
      ? [path, `${path.slice(0, -3)}.ts`, `${path.slice(0, -3)}.tsx`]
      : extension
        ? [path]
        : [path, ...SOURCE_SUFFIXES.map((suffix) => path + suffix)]),
    ...[".ts", ".tsx", ".js", ".jsx"].map((suffix) => resolve(path, `index${suffix}`)),
  ];
  for (const candidate of candidates) {
    const info = await stat(candidate).catch((error: NodeJS.ErrnoException) => {
      if (error.code !== "ENOENT" && error.code !== "ENOTDIR") throw error;
    });
    if (info?.isFile()) return { authored: candidate, canonical: await realpath(candidate) };
  }
}

interface PathAliases {
  readonly base: string;
  readonly paths: ReadonlyArray<readonly [pattern: string, targets: readonly string[]]>;
}

/** Read `compilerOptions.paths` from the nearest tsconfig, following relative `extends`. */
async function findPathAliases(compiler: API, directory: string): Promise<PathAliases | undefined> {
  let current = directory;
  for (;;) {
    const path = resolve(current, "tsconfig.json");
    if (
      await stat(path).then(
        (info) => info.isFile(),
        () => false,
      )
    )
      return readPathAliases(compiler, path, new Set());
    const parent = dirname(current);
    if (parent === current) return undefined;
    current = parent;
  }
}

async function readPathAliases(compiler: API, path: string, seen: Set<string>): Promise<PathAliases | undefined> {
  if (seen.has(path)) return undefined;
  seen.add(path);
  const text = await readFile(path, "utf8").catch(() => undefined);
  if (text === undefined) return undefined;
  const { config } = compiler.parseConfigFileTextToJson(path, text);
  const options = (config as { compilerOptions?: { baseUrl?: unknown; paths?: unknown } } | undefined)?.compilerOptions;
  if (options && typeof options.paths === "object" && options.paths !== null) {
    const base = typeof options.baseUrl === "string" ? resolve(dirname(path), options.baseUrl) : dirname(path);
    const paths = Object.entries(options.paths as Record<string, unknown>).flatMap(([pattern, targets]) =>
      Array.isArray(targets)
        ? [[pattern, targets.filter((target): target is string => typeof target === "string")] as const]
        : [],
    );
    return { base, paths };
  }
  const parent = (config as { extends?: unknown } | undefined)?.extends;
  if (typeof parent === "string" && (parent.startsWith("./") || parent.startsWith("../"))) {
    const target = resolve(dirname(path), parent.endsWith(".json") ? parent : `${parent}.json`);
    return readPathAliases(compiler, target, seen);
  }
  return undefined;
}

/** Map a bare specifier through tsconfig `paths` (one `*` wildcard, as TypeScript allows). */
async function aliasDependency(
  aliases: PathAliases | undefined,
  specifier: string,
): Promise<{ authored: string; canonical: string } | undefined> {
  if (!aliases) return undefined;
  for (const [pattern, targets] of aliases.paths) {
    const star = pattern.indexOf("*");
    let captured: string | undefined;
    if (star === -1) captured = pattern === specifier ? "" : undefined;
    else {
      const prefix = pattern.slice(0, star);
      const suffix = pattern.slice(star + 1);
      if (
        specifier.startsWith(prefix) &&
        specifier.endsWith(suffix) &&
        specifier.length >= prefix.length + suffix.length
      )
        captured = specifier.slice(prefix.length, specifier.length - suffix.length);
    }
    if (captured === undefined) continue;
    for (const target of targets) {
      const found = await resolveSourceFile(resolve(aliases.base, target.replace("*", captured)));
      if (found) return found;
    }
  }
  return undefined;
}

const TYPESCRIPT_SOURCE = new Set([".ts", ".tsx", ".mts", ".jsx"]);

/**
 * Monorepo packages often export raw TypeScript. Node cannot import `.tsx`
 * (or `.ts` under node_modules), so bundle such a package entry like local source.
 */
async function workspaceSourceDependency(
  specifier: string,
  importer: string,
): Promise<{ authored: string; canonical: string } | undefined> {
  let url: string;
  try {
    url = resolveImport(specifier, pathToFileURL(importer).href);
  } catch {
    return undefined;
  }
  if (!url.startsWith("file:")) return undefined;
  const path = fileURLToPath(url);
  if (!TYPESCRIPT_SOURCE.has(extname(path).toLowerCase())) return undefined;
  return { authored: path, canonical: await realpath(path) };
}

function runDeckWorker(entry: string, trackSources: boolean, onSource?: (file: string) => void): Promise<RawElement> {
  return new Promise((resolveDeck, reject) => {
    const worker = new Worker(new URL("./compiled-preview-worker.js", import.meta.url), {
      workerData: { entry, trackSources },
      stdout: true,
      ...(process.execArgv.some((arg) => arg.startsWith("--input-type")) ? { execArgv: [] } : {}),
    });
    worker.stdout.pipe(process.stderr, { end: false });
    worker.on("message", (message: { file: string } | { element: SerializedRawElement }) => {
      try {
        if ("file" in message) onSource?.(message.file);
        else {
          resolveDeck(deserializeRawElement(message.element));
          void worker.terminate();
        }
      } catch (error) {
        reject(error);
        void worker.terminate();
      }
    });
    worker.once("error", reject);
    worker.once("exit", (code) =>
      reject(new Error(`Preview worker exited with code ${code} before returning a deck.`)),
    );
  });
}

function resolvePackage(specifier: string, importer: string): string {
  try {
    return resolveImport(specifier, pathToFileURL(importer).href);
  } catch (error) {
    // Standalone deck files may use the authoring runtime shipped with the CLI.
    // A project's own runtime and its package export conditions take precedence.
    if (
      (error as NodeJS.ErrnoException).code === "ERR_MODULE_NOT_FOUND" &&
      (specifier === "pptx-ui" ||
        specifier.startsWith("pptx-ui/") ||
        specifier.startsWith("@pptx-ui/") ||
        specifier === "react" ||
        specifier.startsWith("react/"))
    ) {
      try {
        return import.meta.resolve(specifier);
      } catch {
        /* report the original project resolution error below */
      }
    }
    throw new Error(`Cannot resolve ${JSON.stringify(specifier)} from ${importer}.`, { cause: error });
  }
}

interface CompiledModule {
  readonly source: string;
  readonly fileName: string;
  readonly code: string;
  readonly references: readonly ModuleReference[];
  readonly jsxImportSource: string;
}

let transpileCount = 0;
export function getTranspileCount(): number {
  return transpileCount;
}

function digest(value: string): string {
  return createHash("sha256").update(value).digest("hex");
}

/** Per-preview caches keep concurrent servers and one-shot builds independent. */
export class DeckSourceLoader {
  private compiled = new Map<string, CompiledModule>();
  private readonly emittedVersions = new Map<string, string>();

  constructor(private readonly emitDirectory?: string) {}

  async load(modulePath: string, onSource?: (file: string) => void, projectRoot?: string): Promise<RawElement> {
    const authoredEntry = resolve(modulePath);
    const entry = await realpath(authoredEntry);
    if (authoredEntry !== entry) onSource?.(authoredEntry);
    const extension = extname(entry).toLowerCase();
    onSource?.(entry);
    if (COMPILED_DECK_EXTENSIONS.has(extension)) return runDeckWorker(entry, true, onSource);
    if (!SOURCE_DECK_EXTENSIONS.has(extension)) {
      throw new Error(`Deck module must be .tsx, .ts, .jsx, .js, .mjs or .cjs. Received ${entry}.`);
    }
    const defaultRoot = await realpath(process.cwd()).catch(() => resolve(process.cwd()));
    const root = projectRoot === undefined ? undefined : await realpath(projectRoot);
    const authoredBase = dirname(authoredEntry);
    const canonicalBase = dirname(entry);
    using compiler = new API();
    const jsxImportSource = await findJsxImportSource(compiler, dirname(entry));
    const aliases = await findPathAliases(compiler, dirname(entry));
    const graph = new Map<string, CompiledModule>();
    const dependencies = new Map<string, Map<string, string>>();
    const visit = async (file: string): Promise<void> => {
      if (graph.has(file)) return;
      if (root !== undefined) {
        const local = relative(root, file);
        if (local === ".." || local.startsWith(`..${sep}`) || isAbsolute(local))
          throw new Error("Deck source import is outside the workspace.");
      }
      onSource?.(file);
      if (authoredBase !== canonicalBase) onSource?.(resolve(authoredBase, relative(canonicalBase, file)));
      const isImage = IMAGE_MEDIA_TYPES.has(extname(file).toLowerCase());
      const bytes = isImage ? await readFile(file) : undefined;
      const source = bytes === undefined ? await readFile(file, "utf8") : `image:${digest(bytes.toString("base64"))}`;
      const fileName = portableSourceFileName(file, root ?? defaultRoot);
      let compiled = this.compiled.get(file);
      if (
        compiled?.source !== source ||
        compiled.fileName !== fileName ||
        compiled.jsxImportSource !== jsxImportSource
      ) {
        const emitted = bytes
          ? { code: imageModule(bytes, file, fileName), references: [] }
          : file.endsWith(".css")
            ? { code: `export default ${JSON.stringify(source)};`, references: [] }
            : file.endsWith(".json")
              ? { code: source, references: [] }
              : transpileDeckSource(compiler, source, fileName, jsxImportSource);
        compiled = { source, fileName, jsxImportSource, ...emitted };
        transpileCount++;
      }

      graph.set(file, compiled);
      const imports = new Map<string, string>();
      dependencies.set(file, imports);
      for (const { kind, value } of compiled.references) {
        if (kind === "source-file") continue;
        let resolved: { authored: string; canonical: string } | undefined;
        if (!relativeImport(value)) {
          if (root !== undefined && /^(?:[a-z][a-z0-9+.-]*:|\/)/iu.test(value) && !value.startsWith("node:"))
            throw new Error("Absolute deck source imports are unsupported in the workspace.");
          if (value.startsWith("node:")) continue;
          resolved = (await aliasDependency(aliases, value)) ?? (await workspaceSourceDependency(value, file));
          if (!resolved) continue;
        } else {
          resolved = await relativeDependency(file, value);
        }
        if (!resolved && /\.(?:css|scss|sass|less)$/iu.test(value))
          throw new Error(unbundledImportMessage(value, fileName));
        if (!resolved) throw new Error(`Cannot resolve ${JSON.stringify(value)} imported by ${fileName}.`);
        const dependency = resolved.canonical;
        if (resolved.authored !== dependency) onSource?.(resolved.authored);
        if (
          !value.endsWith(".css?raw") &&
          !BUNDLED_DECK_EXTENSIONS.has(extname(dependency).toLowerCase()) &&
          !IMAGE_MEDIA_TYPES.has(extname(dependency).toLowerCase()) &&
          !dependency.endsWith(".json")
        ) {
          throw new Error(unbundledImportMessage(value, fileName));
        }
        imports.set(value, dependency);
        await visit(dependency);
      }
    };
    await visit(entry);
    this.compiled = graph;

    const directory = this.emitDirectory ?? (await mkdtemp(resolve(tmpdir(), "pptx-ui-source-")));
    try {
      await mkdir(directory, { recursive: true });
      const names = new Map(
        [...graph.keys()].map((file) => [
          file,
          `${digest(relative(dirname(entry), file))}${file.endsWith(".json") ? ".json" : ".mjs"}`,
        ]),
      );
      for (const [file, compiled] of graph) {
        const chunks: string[] = [];
        let offset = 0;
        for (const { kind, value, start, end } of compiled.references) {
          const dependency = dependencies.get(file)?.get(value);
          const rewritten =
            kind === "source-file"
              ? value
              : dependency !== undefined
                ? `./${names.get(dependency)}`
                : resolvePackage(value, file);
          chunks.push(compiled.code.slice(offset, start), JSON.stringify(rewritten));
          offset = end;
        }
        chunks.push(compiled.code.slice(offset));
        const text = chunks.join("");
        const version = digest(text);
        const path = resolve(directory, names.get(file)!);
        if (!this.emitDirectory || this.emittedVersions.get(path) !== version) {
          await writeFile(path, text, "utf8");
          if (this.emitDirectory) this.emittedVersions.set(path, version);
        }
      }
      return await runDeckWorker(resolve(directory, names.get(entry)!), false);
    } finally {
      if (!this.emitDirectory) await rm(directory, { recursive: true, force: true });
    }
  }
}

const oneShotLoader = new DeckSourceLoader();

export function loadDeckModule(modulePath: string): Promise<RawElement> {
  return oneShotLoader.load(modulePath);
}
