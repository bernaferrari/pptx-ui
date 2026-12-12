import { watch, type FSWatcher } from "node:fs";
import { createServer, type ServerResponse } from "node:http";
import { mkdir, mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, dirname, resolve } from "node:path";
import {
  compile,
  formatDiagnostic,
  type CompileResult,
  type Diagnostic,
  type LayoutEngine,
  type RawElement,
  type TextMeasurer,
} from "@pptx-ui/core";
import { StaticLayoutEngine, YogaLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "pptx-ui/text";
import { renderHtml } from "pptx-ui/render-html";
import { renderPptx } from "pptx-ui/render-pptx";
import { checkImageContrast } from "pptx-ui/node";
import type { RemoteImagePolicy } from "@pptx-ui/core/image-files";
import { installFromRegistry, validateRegistryTree, type InstallRegistryResult } from "./registry/index.js";
import {
  createLayoutSnapshot,
  diffLayoutSnapshots,
  type LayoutDifference,
  type LayoutSnapshot,
} from "@pptx-ui/core/testing";
import { DeckSourceLoader, loadDeckModule, type PreviewErrorDiagnostic } from "./source-loader.js";
import { PreviewSourceWatchers } from "./preview-source-watchers.js";
import { injectPreviewClient, renderBuildErrorPage } from "./preview-workbench.js";

export { DeckSourceLoader, getTranspileCount, loadDeckModule } from "./source-loader.js";

export {
  startStudioServer,
  type StartStudioServerOptions,
  type StudioServerHandle,
  type StudioServerLimits,
} from "./studio-server.js";

export type LayoutEngineName = "static" | "yoga";
export type TextMeasurerName = "skia" | "heuristic";

export interface BuildDeckOptions {
  modulePath: string;
  outputDirectory: string;
  name?: string;
  layout?: LayoutEngineName;
  text?: TextMeasurerName;
  /**
   * Write the `.pptx` even when compilation reports errors. By default a build with
   * errors writes the HTML preview, diagnostics and layout snapshot, removes any stale
   * `.pptx` and manifest, and rejects with {@link DeckBuildError} — the same contract
   * as `toPptx`.
   */
  allowErrors?: boolean;
  /** @deprecated Builds stop on errors by default; use `allowErrors` to opt out. */
  strict?: boolean;
  showFrames?: boolean;
  /** Base directory for relative image assets. Defaults to the deck module directory. */
  cwd?: string;
  /** Hosts `https:` images may be downloaded from. Without it, remote images fail the build. */
  remoteImages?: RemoteImagePolicy;
}

export interface BuildDeckResult {
  compile: CompileResult;
  pptxPath: string;
  htmlPath: string;
  diagnosticsPath: string;
  manifestPath: string;
  layoutSnapshotPath: string;
}

/**
 * Extracts overlay-ready diagnostics from a thrown build error: either the
 * structured `diagnostics` array attached by the transpiler/compiler bridge or
 * a single located authoring error (`source` carries file/line). Exported for
 * the CLI's friendly failure report.
 */
export function previewErrorDiagnostics(error: unknown): PreviewErrorDiagnostic[] | undefined {
  const entries: PreviewErrorDiagnostic[] = [];
  const candidates = (error as { diagnostics?: unknown } | null | undefined)?.diagnostics;
  if (Array.isArray(candidates)) {
    for (const candidate of candidates) {
      if (typeof candidate !== "object" || candidate === null) continue;
      const record = candidate as { message?: unknown; file?: unknown; line?: unknown; source?: unknown };
      if (typeof record.message !== "string") continue;
      const source =
        typeof record.source === "object" && record.source !== null
          ? (record.source as { file?: unknown; line?: unknown })
          : undefined;
      const file =
        typeof record.file === "string" ? record.file : typeof source?.file === "string" ? source.file : undefined;
      const line =
        typeof record.line === "number" ? record.line : typeof source?.line === "number" ? source.line : undefined;
      entries.push({
        message: record.message,
        ...(file === undefined ? {} : { file }),
        ...(line === undefined ? {} : { line }),
      });
    }
  }
  if (entries.length === 0) {
    const located = (error as { source?: unknown } | null | undefined)?.source;
    if (typeof located === "object" && located !== null && error instanceof Error) {
      const record = located as { file?: unknown; line?: unknown };
      const file = typeof record.file === "string" ? record.file : undefined;
      const line = typeof record.line === "number" ? record.line : undefined;
      if (file !== undefined || line !== undefined) {
        entries.push({
          message: error.message,
          ...(file === undefined ? {} : { file }),
          ...(line === undefined ? {} : { line }),
        });
      }
    }
  }
  return entries.length > 0 ? entries : undefined;
}

export async function createLayoutEngine(name: LayoutEngineName = "yoga"): Promise<LayoutEngine> {
  if (name === "static") return new StaticLayoutEngine();
  return YogaLayoutEngine.create();
}

export function createTextMeasurer(name: TextMeasurerName = "skia"): TextMeasurer {
  return name === "heuristic" ? new HeuristicTextMeasurer() : new SkiaTextMeasurer();
}

function sourceName(modulePath: string): string {
  return basename(modulePath)
    .replace(/\.(mjs|cjs|js|tsx|ts|jsx)$/iu, "")
    .replace(/[^a-z0-9-_]+/giu, "-")
    .toLowerCase();
}

/**
 * Output names are filename stems, never paths. Keeping this check at the
 * library boundary protects callers that use buildDeck directly as well as
 * the CLI parser from writing artifacts outside the requested directory.
 */
function outputName(value: string): string {
  const name = value.trim();
  if (
    name.length === 0 ||
    name === "." ||
    name === ".." ||
    /[\u0000-\u001f\u007f]/u.test(name) ||
    /[\\/]/u.test(name)
  ) {
    throw new Error(`Build output name must be a single filename without path separators. Received: ${value}`);
  }
  if (name.endsWith(".")) throw new Error(`Build output name must not end with a dot. Received: ${value}`);
  return name;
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

/**
 * A build stopped because the deck has compile errors. The preview, diagnostics and
 * layout snapshot were still written so the problem can be inspected; no `.pptx` was.
 */
export class DeckBuildError extends Error {
  readonly compile: CompileResult;
  readonly htmlPath: string;
  readonly diagnosticsPath: string;
  readonly layoutSnapshotPath: string;

  constructor(
    compiled: CompileResult,
    paths: { htmlPath: string; diagnosticsPath: string; layoutSnapshotPath: string },
  ) {
    const errors = compiled.diagnostics.filter((diagnostic) => diagnostic.severity === "error");
    super(
      `PPTX UI build stopped: ${errors.length} error(s). No .pptx was written; see ${paths.htmlPath} and ${paths.diagnosticsPath}.\n` +
        errors.map((error) => formatDiagnostic(error)).join("\n"),
    );
    this.name = "DeckBuildError";
    this.compile = compiled;
    this.htmlPath = paths.htmlPath;
    this.diagnosticsPath = paths.diagnosticsPath;
    this.layoutSnapshotPath = paths.layoutSnapshotPath;
  }
}

interface RenderDeckOptions {
  modulePath: string;
  outputDirectory: string;
  name?: string;
  layout?: LayoutEngineName;
  text?: TextMeasurerName;
  allowErrors?: boolean;
  strict?: boolean;
  showFrames?: boolean;
  cwd?: string;
  remoteImages?: RemoteImagePolicy;
}

async function compileAndRenderDeck(element: RawElement, options: RenderDeckOptions): Promise<BuildDeckResult> {
  const layoutEngine = await createLayoutEngine(options.layout);
  const textMeasurer = createTextMeasurer(options.text);
  const assetRoot = resolve(options.cwd ?? dirname(resolve(options.modulePath)));
  const compiled = await checkImageContrast(compile(element, { layoutEngine, textMeasurer, strict: false }), {
    cwd: assetRoot,
    strict: false,
    ...(options.remoteImages === undefined ? {} : { remoteImages: options.remoteImages }),
  });
  const hasErrors = compiled.diagnostics.some((diagnostic) => diagnostic.severity === "error");
  const writePptx = !hasErrors || options.allowErrors === true;
  const outputDirectory = resolve(options.outputDirectory);
  await mkdir(outputDirectory, { recursive: true });
  const name = outputName(options.name ?? sourceName(options.modulePath));
  const pptxPath = resolve(outputDirectory, `${name}.pptx`);
  const htmlPath = resolve(outputDirectory, `${name}.html`);
  const diagnosticsPath = resolve(outputDirectory, `${name}.diagnostics.json`);
  const manifestPath = resolve(outputDirectory, `${name}.manifest.json`);
  const layoutSnapshotPath = resolve(outputDirectory, `${name}.layout.json`);

  const pptx = writePptx
    ? await renderPptx(compiled.deck, {
        outputPath: pptxPath,
        cwd: assetRoot,
        ...(options.remoteImages === undefined ? {} : { remoteImages: options.remoteImages }),
        writeManifest: true,
      })
    : undefined;
  if (!writePptx) {
    // A stale deck from an earlier successful build must not sit next to new error diagnostics.
    await Promise.all([rm(pptxPath, { force: true }), rm(manifestPath, { force: true })]);
  }
  await renderHtml(compiled.deck, {
    outputPath: htmlPath,
    diagnostics: compiled.diagnostics,
    cwd: assetRoot,
    showFrames: options.showFrames ?? false,
  });
  await writeFile(
    diagnosticsPath,
    `${JSON.stringify(
      {
        stats: reproducibleCompileStats(compiled.stats),
        diagnostics: compiled.diagnostics,
        convertedAssets: pptx?.convertedAssets ?? [],
      },
      null,
      2,
    )}\n`,
    "utf8",
  );
  await writeFile(layoutSnapshotPath, `${JSON.stringify(createLayoutSnapshot(compiled.deck), null, 2)}\n`, "utf8");
  if (!writePptx) throw new DeckBuildError(compiled, { htmlPath, diagnosticsPath, layoutSnapshotPath });
  return { compile: compiled, pptxPath, htmlPath, diagnosticsPath, manifestPath, layoutSnapshotPath };
}

function reproducibleCompileStats(stats: CompileResult["stats"]): Omit<CompileResult["stats"], "durationMs"> {
  const { durationMs: _durationMs, ...stable } = stats;
  return stable;
}

export async function buildDeck(options: BuildDeckOptions): Promise<BuildDeckResult> {
  const element = await loadDeckModule(options.modulePath);
  return compileAndRenderDeck(element, options);
}

export async function lintDeckModule(
  modulePath: string,
  options: { layout?: LayoutEngineName; text?: TextMeasurerName; remoteImages?: RemoteImagePolicy } = {},
): Promise<CompileResult> {
  const element = await loadDeckModule(modulePath);
  return checkImageContrast(
    compile(element, {
      layoutEngine: await createLayoutEngine(options.layout),
      textMeasurer: createTextMeasurer(options.text),
    }),
    {
      cwd: dirname(resolve(modulePath)),
      ...(options.remoteImages === undefined ? {} : { remoteImages: options.remoteImages }),
    },
  );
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
  /** Structured overlay entries for the latest failed build. */
  errorDiagnostics?: PreviewErrorDiagnostic[];
  /** Wall-clock duration of the most recent successful build, in ms. */
  buildMs?: number;
  generation: number;
}

function contentType(pathname: string): string {
  if (pathname.endsWith(".pptx")) return "application/vnd.openxmlformats-officedocument.presentationml.presentation";
  if (pathname.endsWith(".json")) return "application/json; charset=utf-8";
  return "text/html; charset=utf-8";
}

/** Upper bound on concurrent `/events` streams; extra requests get 429. */
const MAX_SSE_CLIENTS = 32;

/** First line of a stored build error, stack frames and length capped. */
function healthErrorMessage(errorText: string): string {
  const firstLine = errorText.split("\n", 1)[0] ?? "";
  return firstLine.length > 200 ? `${firstLine.slice(0, 200)}…` : firstLine;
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
 * `.tsx` / `.ts` / `.jsx` decks are bundled with their local relative imports;
 * every graph file is watched and changes trigger a rebuild. The served page
 * carries the preview workbench chrome: artifact bar, slide pager, structured
 * error overlay and rebuild-latency display over the compiler's own HTML.
 */
export async function startDevServer(options: DevServerOptions): Promise<DevServerHandle> {
  const modulePath = resolve(options.modulePath);
  const assetRoot = resolve(options.cwd ?? dirname(modulePath));
  const host = options.host ?? "127.0.0.1";
  const requestedPort = options.port ?? 4141;
  const outputDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-preview-"));
  const state: PreviewState = { generation: 0 };
  const clients = new Set<ServerResponse>();
  let closed = false;
  let building: Promise<void> | undefined;
  let queued = false;
  let debounce: NodeJS.Timeout | undefined;
  let buildSerial = 0;
  const schedule = (): void => {
    if (closed) return;
    clearTimeout(debounce);
    debounce = setTimeout(() => void rebuild(), 120);
  };

  const sources = new PreviewSourceWatchers(schedule);
  const assetWatchers: FSWatcher[] = [];
  const watchPath = (path: string, recursive: boolean, watchers: FSWatcher[]): void => {
    if (closed) return;
    let watcher: FSWatcher;
    try {
      watcher = watch(path, { recursive }, schedule);
    } catch {
      watcher = watch(path, schedule);
    }
    watchers.push(watcher);
    // A watcher created while close() tears the set down must not outlive it.
    if (closed) watcher.close();
  };

  const closeWatchers = (watchers: FSWatcher[]): void => {
    for (const watcher of watchers) watcher.close();
    watchers.length = 0;
  };

  const assets = resolve(assetRoot, "assets");
  if (await pathExists(assets)) watchPath(assets, true, assetWatchers);

  const broadcast = (event: "built" | "build-error", payload: Record<string, unknown>): void => {
    const message = `event: ${event}\ndata: ${JSON.stringify(payload)}\n\n`;
    for (const client of clients) client.write(message);
  };

  const loader = new DeckSourceLoader(resolve(outputDirectory, "bundle"));

  const performBuild = async (): Promise<void> => {
    const buildDirectory = resolve(outputDirectory, `build-${String(++buildSerial).padStart(4, "0")}`);
    const startedAt = Date.now();
    try {
      const element = await loader.load(modulePath, (file) => sources.track(file));
      sources.finish(true);
      const result = await compileAndRenderDeck(element, {
        modulePath,
        outputDirectory: buildDirectory,
        name: "deck",
        layout: options.layout ?? "yoga",
        text: options.text ?? "skia",
        strict: options.strict ?? false,
        cwd: assetRoot,
      });
      const diagnostics = result.compile.diagnostics;
      const errors = diagnostics.filter((diagnostic) => diagnostic.severity === "error").length;
      const warnings = diagnostics.filter((diagnostic) => diagnostic.severity === "warning").length;
      const html = injectPreviewClient(await readFile(result.htmlPath, "utf8"), {
        slideCount: result.compile.stats.slideCount,
        errors,
        warnings,
      });
      const buildMs = Date.now() - startedAt;
      const previousDirectory = state.result ? dirname(state.result.pptxPath) : undefined;
      state.result = result;
      state.html = html;
      delete state.error;
      delete state.errorDiagnostics;
      state.buildMs = buildMs;
      state.generation += 1;
      console.log(
        `[pptx-ui preview] rebuilt deck in ${String(buildMs)} ms (generation ${String(state.generation)}, ${String(errors)} errors, ${String(warnings)} warnings)`,
      );
      broadcast("built", {
        generation: state.generation,
        sourceRevision: result.compile.deck.sourceRevision,
        ms: buildMs,
        errors,
        warnings,
      });
      if (previousDirectory && previousDirectory !== buildDirectory) {
        void rm(previousDirectory, { recursive: true, force: true }).catch(() => undefined);
      }
    } catch (error) {
      sources.finish(false);
      await rm(buildDirectory, { recursive: true, force: true });
      const message = error instanceof Error ? (error.stack ?? error.message) : String(error);
      const errorDiagnostics = previewErrorDiagnostics(error);
      state.error = message;
      if (errorDiagnostics) state.errorDiagnostics = errorDiagnostics;
      else delete state.errorDiagnostics;
      broadcast("build-error", errorDiagnostics ? { message, diagnostics: errorDiagnostics } : { message });
      // A failed initial build must not kill the server: the page and SSE
      // stream below serve the structured error until a rebuild succeeds.
      console.error("[pptx-ui preview] initial build failed; serving the error page. Fix the deck or save to retry.");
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

  await rebuild();

  const server = createServer(async (request, response) => {
    try {
      const requestUrl = new URL(request.url ?? "/", `http://${request.headers.host ?? host}`);
      const pathname = requestUrl.pathname;
      if (request.method !== "GET" && request.method !== "HEAD") {
        send(response, 405, "text/plain; charset=utf-8", "Method not allowed");
        return;
      }
      if (pathname === "/events") {
        if (clients.size >= MAX_SSE_CLIENTS) {
          send(response, 429, "text/plain; charset=utf-8", "Too many preview event streams\n");
          return;
        }
        response.writeHead(200, {
          "content-type": "text/event-stream; charset=utf-8",
          "cache-control": "no-store",
          connection: "keep-alive",
          "x-accel-buffering": "no",
        });
        response.write(`event: ready\ndata: ${JSON.stringify({ generation: state.generation })}\n\n`);
        // A browser opened after a failed initial build must receive the
        // current failure too; otherwise it only sees `ready` and waits
        // forever for an event that was broadcast before it connected.
        if (state.error !== undefined) {
          response.write(
            `event: build-error\ndata: ${JSON.stringify({
              message: state.error,
              ...(state.errorDiagnostics === undefined ? {} : { diagnostics: state.errorDiagnostics }),
            })}\n\n`,
          );
        }
        clients.add(response);
        response.on("error", () => clients.delete(response));
        request.on("close", () => clients.delete(response));
        return;
      }
      if (pathname === "/health") {
        send(
          response,
          200,
          contentType("health.json"),
          `${JSON.stringify(
            {
              status: state.error ? "degraded" : "ok",
              generation: state.generation,
              sourceRevision: state.result?.compile.deck.sourceRevision,
              ...(state.error === undefined ? {} : { error: healthErrorMessage(state.error) }),
            },
            null,
            2,
          )}\n`,
        );
        return;
      }
      if (pathname === "/") {
        if (state.html) {
          send(response, 200, contentType("index.html"), state.html);
          return;
        }
        send(
          response,
          503,
          contentType("index.html"),
          renderBuildErrorPage(state.errorDiagnostics ?? [], state.error ?? "PPTX UI preview is building."),
        );
        return;
      }
      const artifacts = state.result;
      const artifactPath =
        pathname === "/deck.pptx"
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
    closed = true;
    clearTimeout(debounce);
    sources.close();
    closeWatchers(assetWatchers);
    await rm(outputDirectory, { recursive: true, force: true });
    throw error;
  }
  const address = server.address();
  if (!address || typeof address === "string") throw new Error("Unable to determine preview server address.");
  const url = `http://${host.includes(":") ? `[${host}]` : host}:${address.port}`;

  const heartbeat = setInterval(() => {
    for (const client of clients) {
      // Prune sockets that died without a close event so the client cap
      // reflects live streams only.
      if (!client.write(": heartbeat\n\n")) continue;
      if (client.writableEnded || client.destroyed) clients.delete(client);
    }
  }, 15_000);
  heartbeat.unref();
  let closePromise: Promise<void> | undefined;
  const close = async (): Promise<void> => {
    if (closePromise) return closePromise;
    closed = true;
    clearTimeout(debounce);
    clearInterval(heartbeat);
    // Wait for an in-flight rebuild so it cannot recreate watchers or
    // touch state after teardown.
    while (building !== undefined) {
      try {
        await building;
      } catch {
        // Build failures must not prevent teardown.
      }
    }
    sources.close();
    closeWatchers(assetWatchers);
    for (const client of clients) client.end();
    clients.clear();
    closePromise = (async (): Promise<void> => {
      await new Promise<void>((resolveClose, rejectClose) => {
        server.close((error) => (error ? rejectClose(error) : resolveClose()));
      });
      await rm(outputDirectory, { recursive: true, force: true });
    })();
    return closePromise;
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
