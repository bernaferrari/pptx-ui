import { watch, type FSWatcher } from "node:fs";
import { createServer, type ServerResponse } from "node:http";
import { mkdir, mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, dirname, extname, isAbsolute, relative, resolve, sep } from "node:path";
import { pathToFileURL } from "node:url";
import ts from "typescript";
import {
  compile,
  formatDiagnostic,
  fromDeckSpec,
  isDeckSpec,
  PPTX_UI_ELEMENT,
  type CompileResult,
  type Diagnostic,
  type LayoutEngine,
  type RawElement,
  type TextMeasurer,
} from "@pptx-ui/core";
import { StaticLayoutEngine, YogaLayoutEngine } from "@pptx-ui/layout";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "@pptx-ui/text";
import { renderHtml } from "@pptx-ui/render-html";
import { renderPptx } from "@pptx-ui/render-pptx";
import { installFromRegistry, validateRegistryTree, type InstallRegistryResult } from "@pptx-ui/registry";
import { createLayoutSnapshot, diffLayoutSnapshots, type LayoutDifference, type LayoutSnapshot } from "@pptx-ui/testing";

export { startStudioServer, type StartStudioServerOptions, type StudioServerHandle, type StudioServerLimits } from "./studio-server.js";

export type LayoutEngineName = "static" | "yoga";
export type TextMeasurerName = "skia" | "heuristic";

export interface BuildDeckOptions {
  modulePath: string;
  outputDirectory: string;
  name?: string;
  layout?: LayoutEngineName;
  text?: TextMeasurerName;
  strict?: boolean;
  showFrames?: boolean;
  /** Base directory for relative image assets. Defaults to the deck module directory. */
  cwd?: string;
}

export interface BuildDeckResult {
  compile: CompileResult;
  pptxPath: string;
  htmlPath: string;
  diagnosticsPath: string;
  manifestPath: string;
  layoutSnapshotPath: string;
}

function isRawElement(value: unknown): value is RawElement {
  return typeof value === "object" && value !== null && (value as { $$typeof?: unknown }).$$typeof === PPTX_UI_ELEMENT;
}

const COMPILED_DECK_EXTENSIONS = new Set([".js", ".mjs", ".cjs"]);
const SOURCE_DECK_EXTENSIONS = new Set([".ts", ".tsx", ".jsx"]);

async function importDeckExport(absolute: string): Promise<RawElement> {
  const module = await import(`${pathToFileURL(absolute).href}?pptx-ui=${Date.now()}`) as Record<string, unknown>;
  const candidate = module.deck ?? module.default;
  if (isDeckSpec(candidate)) return fromDeckSpec(candidate);
  if (!isRawElement(candidate)) {
    throw new Error(`Deck module ${absolute} must export a PPTX UI <Deck> or DeckSpec as \`deck\` or default.`);
  }
  return candidate;
}

function formatTranspileDiagnostics(diagnostics: readonly ts.Diagnostic[], fileName: string): string {
  return diagnostics
    .filter((diagnostic) => diagnostic.category === ts.DiagnosticCategory.Error)
    .map((diagnostic) => {
      const text = ts.flattenDiagnosticMessageText(diagnostic.messageText, "\n");
      if (diagnostic.file && diagnostic.start !== undefined) {
        const { line, character } = diagnostic.file.getLineAndCharacterOfPosition(diagnostic.start);
        return `${diagnostic.file.fileName}:${line + 1}:${character + 1} ${text}`;
      }
      return `${fileName}: ${text}`;
    })
    .join("\n");
}

function assertSingleSourceFile(code: string): void {
  const relative = /["'](\.[^"']+\.(?:tsx|ts|jsx))["']/iu.exec(code);
  if (relative?.[1]) {
    throw new Error(`Source preview compiles one source file. Import compiled JavaScript instead of ${relative[1]}.`);
  }
}

function rewriteModuleSpecifiers(code: string, parentFile: string): string {
  assertSingleSourceFile(code);
  const parentUrl = pathToFileURL(parentFile);
  return code.replace(/((?:from|import)\s+)["']([^"']+)["']/gu, (full, prefix: string, spec: string) => {
    if (spec.startsWith("node:") || spec.startsWith("data:") || spec.startsWith("file:")) return full;
    if (spec.startsWith("./") || spec.startsWith("../")) {
      return `${prefix}${JSON.stringify(pathToFileURL(resolve(dirname(parentFile), spec)).href)}`;
    }
    try {
      return `${prefix}${JSON.stringify(import.meta.resolve(spec, parentUrl))}`;
    } catch {
      throw new Error(`Cannot resolve ${JSON.stringify(spec)} from ${parentFile}.`);
    }
  });
}

function portableSourceFileName(absolute: string, projectRoot = process.cwd()): string {
  const relativePath = relative(resolve(projectRoot), absolute);
  const isInsideProject = relativePath.length > 0
    && relativePath !== ".."
    && !relativePath.startsWith(`..${sep}`)
    && !isAbsolute(relativePath);
  if (isInsideProject) return relativePath.split(sep).join("/");

  // A source file outside the working project may still be previewed, but its
  // host path must not become authored metadata or leak into portable output.
  const safeName = basename(absolute)
    .replace(/[\0-\x1f\x7f/\\]/gu, "-")
    .replace(/^([A-Za-z][A-Za-z0-9+.-]*):/u, "$1-");
  return safeName || "deck.tsx";
}

async function loadSourceDeckModule(absolute: string): Promise<RawElement> {
  const source = await readFile(absolute, "utf8");
  assertSingleSourceFile(source);
  const sourceFileName = portableSourceFileName(absolute);
  const transpiled = ts.transpileModule(source, {
    fileName: sourceFileName,
    reportDiagnostics: true,
    compilerOptions: {
      module: ts.ModuleKind.ESNext,
      target: ts.ScriptTarget.ES2022,
      jsx: ts.JsxEmit.ReactJSXDev,
      jsxImportSource: "@pptx-ui/jsx",
      moduleResolution: ts.ModuleResolutionKind.Bundler,
      esModuleInterop: true,
      isolatedModules: true,
      skipLibCheck: true,
      sourceMap: false,
    },
  });
  const diagnosticText = formatTranspileDiagnostics(transpiled.diagnostics ?? [], sourceFileName);
  if (diagnosticText) throw new Error(diagnosticText);
  const rewritten = rewriteModuleSpecifiers(transpiled.outputText, absolute);
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-source-"));
  const compiledPath = resolve(directory, `${basename(absolute, extname(absolute))}.mjs`);
  try {
    await writeFile(compiledPath, rewritten, "utf8");
    return await importDeckExport(compiledPath);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}

export async function loadDeckModule(modulePath: string): Promise<RawElement> {
  const absolute = resolve(modulePath);
  const extension = extname(absolute).toLowerCase();
  if (SOURCE_DECK_EXTENSIONS.has(extension)) return loadSourceDeckModule(absolute);
  if (!COMPILED_DECK_EXTENSIONS.has(extension)) {
    throw new Error(`Deck module must be .tsx, .ts, .jsx, .js, .mjs or .cjs. Received ${absolute}.`);
  }
  return importDeckExport(absolute);
}

export async function createLayoutEngine(name: LayoutEngineName = "yoga"): Promise<LayoutEngine> {
  if (name === "static") return new StaticLayoutEngine();
  return YogaLayoutEngine.create();
}

export function createTextMeasurer(name: TextMeasurerName = "skia"): TextMeasurer {
  return name === "heuristic" ? new HeuristicTextMeasurer() : new SkiaTextMeasurer();
}

function sourceName(modulePath: string): string {
  return basename(modulePath).replace(/\.(mjs|cjs|js|tsx|ts|jsx)$/iu, "").replace(/[^a-z0-9-_]+/giu, "-").toLowerCase();
}

function diagnosticsSummary(diagnostics: readonly Diagnostic[]): { errors: number; warnings: number; info: number } {
  return diagnostics.reduce(
    (result, diagnostic) => {
      const key = diagnostic.severity === "error" ? "errors" : diagnostic.severity === "warning" ? "warnings" : "info";
      result[key] += 1;
      return result;
    },
    { errors: 0, warnings: 0, info: 0 } as { errors: number; warnings: number; info: number },
  );
}

export async function buildDeck(options: BuildDeckOptions): Promise<BuildDeckResult> {
  const element = await loadDeckModule(options.modulePath);
  const layoutEngine = await createLayoutEngine(options.layout);
  const textMeasurer = createTextMeasurer(options.text);
  const compiled = compile(element, {
    layoutEngine,
    textMeasurer,
    strict: options.strict ?? false,
  });
  const outputDirectory = resolve(options.outputDirectory);
  await mkdir(outputDirectory, { recursive: true });
  const name = options.name ?? sourceName(options.modulePath);
  const pptxPath = resolve(outputDirectory, `${name}.pptx`);
  const htmlPath = resolve(outputDirectory, `${name}.html`);
  const diagnosticsPath = resolve(outputDirectory, `${name}.diagnostics.json`);
  const manifestPath = resolve(outputDirectory, `${name}.manifest.json`);
  const layoutSnapshotPath = resolve(outputDirectory, `${name}.layout.json`);
  const assetRoot = resolve(options.cwd ?? dirname(resolve(options.modulePath)));

  const pptx = await renderPptx(compiled.deck, {
    outputPath: pptxPath,
    cwd: assetRoot,
    writeManifest: true,
  });
  await renderHtml(compiled.deck, {
    outputPath: htmlPath,
    diagnostics: compiled.diagnostics,
    cwd: assetRoot,
    showFrames: options.showFrames ?? false,
  });
  await writeFile(diagnosticsPath, `${JSON.stringify({
    stats: compiled.stats,
    diagnostics: compiled.diagnostics,
    convertedAssets: pptx.convertedAssets,
  }, null, 2)}\n`, "utf8");
  await writeFile(layoutSnapshotPath, `${JSON.stringify(createLayoutSnapshot(compiled.deck), null, 2)}\n`, "utf8");
  return { compile: compiled, pptxPath, htmlPath, diagnosticsPath, manifestPath, layoutSnapshotPath };
}

export async function lintDeckModule(
  modulePath: string,
  options: { layout?: LayoutEngineName; text?: TextMeasurerName } = {},
): Promise<CompileResult> {
  const element = await loadDeckModule(modulePath);
  return compile(element, {
    layoutEngine: await createLayoutEngine(options.layout),
    textMeasurer: createTextMeasurer(options.text),
  });
}

export async function inspectManifest(path: string): Promise<Record<string, unknown>> {
  const value = JSON.parse(await readFile(resolve(path), "utf8")) as Record<string, unknown>;
  return value;
}

export function printDiagnostics(result: CompileResult): void {
  for (const diagnostic of result.diagnostics) console.log(formatDiagnostic(diagnostic));
  const summary = diagnosticsSummary(result.diagnostics);
  console.log(
    `${result.stats.slideCount} slides · ${result.stats.nodeCount} nodes · ${summary.errors} errors · ${summary.warnings} warnings · ${result.stats.durationMs.toFixed(1)}ms`,
  );
}


export interface AddRegistryItemOptions {
  registryPath: string;
  itemName: string;
  projectRoot?: string;
  overwrite?: boolean;
  dryRun?: boolean;
}

export async function addRegistryItem(options: AddRegistryItemOptions): Promise<InstallRegistryResult> {
  return installFromRegistry(options.registryPath, options.itemName, {
    projectRoot: options.projectRoot ?? process.cwd(),
    overwrite: options.overwrite ?? false,
    dryRun: options.dryRun ?? false,
  });
}

export async function validateRegistry(path: string): Promise<{ name: string; items: number; files: number }> {
  const registry = await validateRegistryTree(path);
  return { name: registry.name, items: registry.itemCount, files: registry.fileCount };
}


export async function snapshotDeckModule(
  modulePath: string,
  outputPath: string,
  options: { layout?: LayoutEngineName; text?: TextMeasurerName; precision?: number } = {},
): Promise<LayoutSnapshot> {
  const result = await lintDeckModule(modulePath, options);
  const snapshot = createLayoutSnapshot(result.deck, { precision: options.precision ?? 2 });
  const target = resolve(outputPath);
  await mkdir(dirname(target), { recursive: true });
  await writeFile(target, `${JSON.stringify(snapshot, null, 2)}\n`, "utf8");
  return snapshot;
}

export async function diffSnapshotFiles(
  beforePath: string,
  afterPath: string,
  tolerance = 0.5,
): Promise<LayoutDifference[]> {
  const before = JSON.parse(await readFile(resolve(beforePath), "utf8")) as LayoutSnapshot;
  const after = JSON.parse(await readFile(resolve(afterPath), "utf8")) as LayoutSnapshot;
  return diffLayoutSnapshots(before, after, { tolerance });
}

export interface DevServerOptions {
  modulePath: string;
  host?: string;
  port?: number;
  layout?: LayoutEngineName;
  text?: TextMeasurerName;
  strict?: boolean;
  /** Base directory for relative image assets. Defaults to the deck module directory. */
  cwd?: string;
}

export interface DevServerHandle {
  readonly url: string;
  readonly host: string;
  readonly port: number;
  readonly outputDirectory: string;
  rebuild(): Promise<void>;
  close(): Promise<void>;
}

interface PreviewState {
  html?: string;
  result?: BuildDeckResult;
  error?: string;
  generation: number;
}

function injectPreviewClient(html: string): string {
  const client = `<script data-pptx-ui-preview>
(() => {
  const overlayId = "pptx-ui-build-error";
  const removeOverlay = () => document.getElementById(overlayId)?.remove();
  const showError = (message) => {
    removeOverlay();
    const overlay = document.createElement("pre");
    overlay.id = overlayId;
    overlay.textContent = message;
    Object.assign(overlay.style, {
      position: "fixed", left: "16px", right: "16px", bottom: "16px", zIndex: "2147483647",
      maxHeight: "40vh", overflow: "auto", margin: "0", padding: "16px 18px",
      whiteSpace: "pre-wrap", font: "12px/1.5 ui-monospace, SFMono-Regular, Menlo, monospace",
      color: "#fff", background: "rgba(122, 20, 35, .96)", border: "1px solid rgba(255,255,255,.25)",
      borderRadius: "12px", boxShadow: "0 18px 60px rgba(0,0,0,.35)"
    });
    document.body.appendChild(overlay);
  };
  const events = new EventSource("/events");
  events.addEventListener("built", () => { removeOverlay(); location.reload(); });
  events.addEventListener("build-error", (event) => {
    try { showError(JSON.parse(event.data).message); }
    catch { showError(event.data || "PPTX UI build failed."); }
  });
})();
</script>`;
  return html.includes("</body>") ? html.replace("</body>", `${client}</body>`) : `${html}${client}`;
}

function contentType(pathname: string): string {
  if (pathname.endsWith(".pptx")) return "application/vnd.openxmlformats-officedocument.presentationml.presentation";
  if (pathname.endsWith(".json")) return "application/json; charset=utf-8";
  return "text/html; charset=utf-8";
}

function send(response: ServerResponse, status: number, type: string, body: string | Buffer): void {
  response.writeHead(status, {
    "content-type": type,
    "cache-control": "no-store, max-age=0",
    "x-content-type-options": "nosniff",
  });
  response.end(body);
}

async function pathExists(path: string): Promise<boolean> {
  try {
    await stat(path);
    return true;
  } catch {
    return false;
  }
}

/**
 * Starts a loopback-first live inspection server for a compiled deck module.
 *
 * Serves a fixed set of generated artifacts rather than an arbitrary directory.
 * `.tsx` / `.ts` / `.jsx` decks are transpiled one file at a time; multi-file
 * TypeScript graphs still need `tsc`, Vite or tsup.
 */
export async function startDevServer(options: DevServerOptions): Promise<DevServerHandle> {
  const modulePath = resolve(options.modulePath);
  const assetRoot = resolve(options.cwd ?? dirname(modulePath));
  const host = options.host ?? "127.0.0.1";
  const requestedPort = options.port ?? 4141;
  const outputDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-preview-"));
  const state: PreviewState = { generation: 0 };
  const clients = new Set<ServerResponse>();
  const watchers: FSWatcher[] = [];
  let closed = false;
  let building: Promise<void> | undefined;
  let queued = false;
  let debounce: NodeJS.Timeout | undefined;
  let buildSerial = 0;

  const broadcast = (event: "built" | "build-error", payload: Record<string, unknown>): void => {
    const message = `event: ${event}\ndata: ${JSON.stringify(payload)}\n\n`;
    for (const client of clients) client.write(message);
  };

  const performBuild = async (): Promise<void> => {
    const buildDirectory = resolve(outputDirectory, `build-${String(++buildSerial).padStart(4, "0")}`);
    try {
      const result = await buildDeck({
        modulePath,
        outputDirectory: buildDirectory,
        name: "deck",
        layout: options.layout ?? "yoga",
        text: options.text ?? "skia",
        strict: options.strict ?? false,
        cwd: assetRoot,
      });
      const html = injectPreviewClient(await readFile(result.htmlPath, "utf8"));
      const previousDirectory = state.result ? dirname(state.result.pptxPath) : undefined;
      state.result = result;
      state.html = html;
      delete state.error;
      state.generation += 1;
      broadcast("built", {
        generation: state.generation,
        sourceRevision: result.compile.deck.sourceRevision,
        errors: result.compile.diagnostics.filter((diagnostic) => diagnostic.severity === "error").length,
        warnings: result.compile.diagnostics.filter((diagnostic) => diagnostic.severity === "warning").length,
      });
      if (previousDirectory && previousDirectory !== buildDirectory) {
        void rm(previousDirectory, { recursive: true, force: true }).catch(() => undefined);
      }
    } catch (error) {
      await rm(buildDirectory, { recursive: true, force: true });
      const message = error instanceof Error ? error.stack ?? error.message : String(error);
      state.error = message;
      broadcast("build-error", { message });
      if (!state.result) throw error;
    }
  };

  const rebuild = async (): Promise<void> => {
    if (closed) return;
    if (building) {
      queued = true;
      return building;
    }
    building = (async () => {
      do {
        queued = false;
        await performBuild();
      } while (queued && !closed);
    })();
    try {
      await building;
    } finally {
      building = undefined;
    }
  };

  try {
    await rebuild();
  } catch (error) {
    await rm(outputDirectory, { recursive: true, force: true });
    throw error;
  }

  const server = createServer(async (request, response) => {
    try {
      const requestUrl = new URL(request.url ?? "/", `http://${request.headers.host ?? host}`);
      const pathname = requestUrl.pathname;
      if (request.method !== "GET" && request.method !== "HEAD") {
        send(response, 405, "text/plain; charset=utf-8", "Method not allowed");
        return;
      }
      if (pathname === "/events") {
        response.writeHead(200, {
          "content-type": "text/event-stream; charset=utf-8",
          "cache-control": "no-store",
          connection: "keep-alive",
          "x-accel-buffering": "no",
        });
        response.write(`event: ready\ndata: ${JSON.stringify({ generation: state.generation })}\n\n`);
        clients.add(response);
        request.on("close", () => clients.delete(response));
        return;
      }
      if (pathname === "/health") {
        send(response, 200, contentType("health.json"), `${JSON.stringify({
          status: state.error ? "degraded" : "ok",
          generation: state.generation,
          sourceRevision: state.result?.compile.deck.sourceRevision,
          error: state.error,
        }, null, 2)}\n`);
        return;
      }
      if (pathname === "/") {
        const html = state.html ?? `<pre>${state.error ?? "PPTX UI preview is building."}</pre>`;
        send(response, state.html ? 200 : 503, contentType("index.html"), html);
        return;
      }
      const artifacts = state.result;
      const artifactPath = pathname === "/deck.pptx"
        ? artifacts?.pptxPath
        : pathname === "/manifest.json"
          ? artifacts?.manifestPath
          : pathname === "/diagnostics.json"
            ? artifacts?.diagnosticsPath
            : pathname === "/layout.json"
              ? artifacts?.layoutSnapshotPath
              : undefined;
      if (!artifactPath) {
        send(response, 404, "text/plain; charset=utf-8", "Not found");
        return;
      }
      const body = request.method === "HEAD" ? Buffer.alloc(0) : await readFile(artifactPath);
      send(response, 200, contentType(pathname), body);
    } catch (error) {
      send(response, 500, "text/plain; charset=utf-8", error instanceof Error ? error.message : String(error));
    }
  });

  try {
    await new Promise<void>((resolveListen, rejectListen) => {
      server.once("error", rejectListen);
      server.listen(requestedPort, host, () => {
        server.off("error", rejectListen);
        resolveListen();
      });
    });
  } catch (error) {
    await rm(outputDirectory, { recursive: true, force: true });
    throw error;
  }
  const address = server.address();
  if (!address || typeof address === "string") throw new Error("Unable to determine preview server address.");
  const url = `http://${host.includes(":") ? `[${host}]` : host}:${address.port}`;

  const schedule = (): void => {
    if (closed) return;
    if (debounce) clearTimeout(debounce);
    debounce = setTimeout(() => void rebuild(), 120);
  };
  const watchPath = (path: string, recursive: boolean): void => {
    try {
      watchers.push(watch(path, { recursive }, schedule));
    } catch {
      watchers.push(watch(path, schedule));
    }
  };
  watchPath(dirname(modulePath), true);
  const assets = resolve(assetRoot, "assets");
  if (assets !== dirname(modulePath) && await pathExists(assets)) watchPath(assets, true);

  const heartbeat = setInterval(() => {
    for (const client of clients) client.write(": heartbeat\n\n");
  }, 15_000);
  heartbeat.unref();

  const close = async (): Promise<void> => {
    if (closed) return;
    closed = true;
    if (debounce) clearTimeout(debounce);
    clearInterval(heartbeat);
    for (const watcher of watchers) watcher.close();
    for (const client of clients) client.end();
    clients.clear();
    await new Promise<void>((resolveClose, rejectClose) => {
      server.close((error) => error ? rejectClose(error) : resolveClose());
    });
    await rm(outputDirectory, { recursive: true, force: true });
  };

  return {
    url,
    host,
    port: address.port,
    outputDirectory,
    rebuild,
    close,
  };
}
