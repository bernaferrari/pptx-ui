import { Worker } from "node:worker_threads";
import { deserializeRawElement, type SerializedRawElement } from "@pptx-ui/core";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, dirname, extname, isAbsolute, relative, resolve, sep } from "node:path";
import { pathToFileURL } from "node:url";
import ts from "@typescript/typescript6";
import { resolve as resolveImport } from "import-meta-resolve";
import type { RawElement } from "@pptx-ui/core";
import { importDeckExport } from "./deck-export.js";

const COMPILED_DECK_EXTENSIONS = new Set([".js", ".mjs", ".cjs"]);
const SOURCE_DECK_EXTENSIONS = new Set([".ts", ".tsx", ".jsx"]);

export interface PreviewErrorDiagnostic {
  readonly message: string;
  readonly file?: string;
  readonly line?: number;
}

function transpileFailures(
  diagnostics: readonly ts.Diagnostic[],
  fileName: string,
): { text: string; entries: PreviewErrorDiagnostic[] } {
  const entries: PreviewErrorDiagnostic[] = [];
  const lines: string[] = [];
  for (const diagnostic of diagnostics) {
    if (diagnostic.category !== ts.DiagnosticCategory.Error) continue;
    const message = ts.flattenDiagnosticMessageText(diagnostic.messageText, "\n");
    let text: string;
    if (diagnostic.file && diagnostic.start !== undefined) {
      const { line, character } = diagnostic.file.getLineAndCharacterOfPosition(diagnostic.start);
      const located: PreviewErrorDiagnostic = { message, file: diagnostic.file.fileName, line: line + 1 };
      entries.push(located);
      text = `${diagnostic.file.fileName}:${line + 1}:${character + 1} ${message}`;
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

function transpileDeckSource(source: string, fileName: string): string {
  const transpiled = ts.transpileModule(source, {
    fileName,
    reportDiagnostics: true,
    compilerOptions: {
      module: ts.ModuleKind.ESNext,
      target: ts.ScriptTarget.ES2022,
      jsx: ts.JsxEmit.ReactJSXDev,
      jsxImportSource: "@pptx-ui/react",
      moduleResolution: ts.ModuleResolutionKind.Bundler,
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
  return transpiled.outputText;
}

/** Locations in emitted JS; type-only imports have already been erased by TypeScript. */
interface ModuleSpecifier {
  readonly value: string;
  readonly start: number;
  readonly end: number;
}

function staticSpecifiers(code: string): ModuleSpecifier[] {
  const file = ts.createSourceFile("deck.mjs", code, ts.ScriptTarget.ESNext, false, ts.ScriptKind.JS);
  const result: ModuleSpecifier[] = [];
  for (const statement of file.statements) {
    if (!ts.isImportDeclaration(statement) && !ts.isExportDeclaration(statement)) continue;
    const literal = statement.moduleSpecifier;
    if (literal && ts.isStringLiteral(literal)) {
      result.push({ value: literal.text, start: literal.getStart(file), end: literal.end });
    }
  }
  return result;
}

function relativeImport(specifier: string): boolean {
  return specifier.startsWith("./") || specifier.startsWith("../");
}

function relativeDependency(importer: string, specifier: string): string {
  const path = specifier.endsWith(".css?raw") ? specifier.slice(0, -4) : specifier;
  return resolve(dirname(importer), path);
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
  readonly specifiers: readonly ModuleSpecifier[];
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

  async load(modulePath: string, onSource?: (file: string) => void): Promise<RawElement> {
    const entry = resolve(modulePath);
    const extension = extname(entry).toLowerCase();
    onSource?.(entry);
    if (COMPILED_DECK_EXTENSIONS.has(extension)) {
      return new Promise<RawElement>((resolveDeck, reject) => {
        const worker = new Worker(new URL("./compiled-preview-worker.js", import.meta.url), {
          workerData: entry,
          ...(process.execArgv.some((arg) => arg.startsWith("--input-type")) ? { execArgv: [] } : {}),
        });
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
    if (!SOURCE_DECK_EXTENSIONS.has(extension)) {
      throw new Error(`Deck module must be .tsx, .ts, .jsx, .js, .mjs or .cjs. Received ${entry}.`);
    }
    const graph = new Map<string, CompiledModule>();
    const visiting = new Set<string>();
    const visit = async (file: string, importedBy?: { specifier: string; importer: string }): Promise<void> => {
      if (graph.has(file)) return;
      if (visiting.has(file)) {
        const chain = [...visiting, file]
          .slice([...visiting].indexOf(file))
          .map((path) => portableSourceFileName(path));
        throw new Error(`Circular deck module import: ${chain.join(" -> ")}.`);
      }
      visiting.add(file);
      onSource?.(file);
      let source: string;
      try {
        source = await readFile(file, "utf8");
      } catch (error) {
        if (importedBy && (error as NodeJS.ErrnoException).code === "ENOENT") {
          throw new Error(
            `Cannot resolve ${JSON.stringify(importedBy.specifier)} imported by ${portableSourceFileName(importedBy.importer)}: ${file} does not exist.`,
            { cause: error },
          );
        }
        throw error;
      }
      const fileName = portableSourceFileName(file);
      let compiled = this.compiled.get(file);
      if (compiled?.source !== source || compiled.fileName !== fileName) {
        if (file.endsWith(".css")) {
          compiled = { source, fileName, code: `export default ${JSON.stringify(source)};`, specifiers: [] };
        } else {
          const code = transpileDeckSource(source, fileName);
          compiled = { source, fileName, code, specifiers: staticSpecifiers(code) };
          transpileCount++;
        }
      }
      for (const { value } of compiled.specifiers) {
        if (!relativeImport(value)) continue;
        const dependency = relativeDependency(file, value);
        if (!value.endsWith(".css?raw") && !BUNDLED_DECK_EXTENSIONS.has(extname(dependency).toLowerCase())) {
          throw new Error(
            `Cannot bundle ${JSON.stringify(value)} imported by ${fileName}: supported relative dependencies are .ts, .tsx, .jsx, .mjs, .js and .css?raw.`,
          );
        }
        await visit(dependency, { specifier: value, importer: file });
      }
      visiting.delete(file);
      graph.set(file, compiled);
    };
    await visit(entry);
    this.compiled = graph;

    const directory = this.emitDirectory ?? (await mkdtemp(resolve(tmpdir(), "pptx-ui-source-")));
    try {
      await mkdir(directory, { recursive: true });
      // Children are visited before their importers. A parent's emitted bytes
      // directly include each child's content version, including transitive edits.
      const imports = new Map<string, string>();
      for (const [file, compiled] of graph) {
        const chunks: string[] = [];
        let offset = 0;
        for (const { value, start, end } of compiled.specifiers) {
          const rewritten = relativeImport(value)
            ? imports.get(relativeDependency(file, value))
            : resolvePackage(value, file);
          if (rewritten === undefined) throw new Error(`Missing bundled import ${value} in ${file}.`);
          chunks.push(compiled.code.slice(offset, start), JSON.stringify(rewritten));
          offset = end;
        }
        chunks.push(compiled.code.slice(offset));
        const text = chunks.join("");
        const version = digest(text);
        // Hash the complete source identity including its extension. This works
        // for sibling .ts/.js files, outside imports and URL-special filenames.
        const name = `${digest(relative(dirname(entry), file))}.mjs`;
        const path = resolve(directory, name);
        if (!this.emitDirectory || this.emittedVersions.get(path) !== version) {
          await writeFile(path, text, "utf8");
          if (this.emitDirectory) this.emittedVersions.set(path, version);
        }
        imports.set(file, `./${name}?pptx-ui=${version}`);
        if (file === entry) return await importDeckExport(path, version);
      }
      throw new Error(`Missing bundled deck entry ${entry}.`);
    } finally {
      if (!this.emitDirectory) await rm(directory, { recursive: true, force: true });
    }
  }
}

const oneShotLoader = new DeckSourceLoader();

export function loadDeckModule(modulePath: string): Promise<RawElement> {
  return oneShotLoader.load(modulePath);
}
