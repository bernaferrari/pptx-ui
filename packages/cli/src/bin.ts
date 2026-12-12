#!/usr/bin/env node
import { access, mkdir, readFile, writeFile } from "node:fs/promises";
import { basename, dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";

const { version: CLI_VERSION } = JSON.parse(await readFile(new URL("../package.json", import.meta.url), "utf8")) as {
  version: string;
};

interface ParsedArgs {
  command?: string;
  positional: string[];
  flags: Map<string, string | boolean>;
}

function parse(argv: readonly string[]): ParsedArgs {
  const [command, ...rest] = argv;
  if (command === "--help" || command === "-h") return { command: "help", positional: [], flags: new Map() };
  if (command === "--version" || command === "-v") return { command: "version", positional: [], flags: new Map() };
  const { values, positionals } = parseArgs({
    args: rest,
    allowPositionals: true,
    options: {
      help: { type: "boolean", short: "h" },
      template: { type: "string" },
      list: { type: "boolean" },
      verbose: { type: "boolean" },
      strict: { type: "boolean" },
      "allow-errors": { type: "boolean" },
      frames: { type: "boolean" },
      force: { type: "boolean" },
      overwrite: { type: "boolean" },
      "dry-run": { type: "boolean" },
      out: { type: "string" },
      name: { type: "string" },
      layout: { type: "string" },
      text: { type: "string" },
      port: { type: "string" },
      host: { type: "string" },
      cwd: { type: "string" },
      "allow-image-host": { type: "string" },
      precision: { type: "string" },
      tolerance: { type: "string" },
      registry: { type: "string" },
      root: { type: "string" },
    },
  });
  const flags = new Map<string, string | boolean>();
  for (const [name, value] of Object.entries(values)) {
    if (value !== undefined) flags.set(name, value);
  }
  return { ...(command === undefined ? {} : { command }), positional: positionals, flags };
}

function stringFlag(args: ParsedArgs, name: string): string | undefined {
  const value = args.flags.get(name);
  return typeof value === "string" ? value : undefined;
}

/** `--allow-image-host a.example.com,*.cdn.example.com` → the remote image policy. */
function remoteImagesFlag(args: ParsedArgs): { allow: string[] } | undefined {
  const value = stringFlag(args, "allow-image-host");
  if (value === undefined) return undefined;
  const allow = value
    .split(",")
    .map((host) => host.trim())
    .filter(Boolean);
  if (allow.length === 0) throw new Error("--allow-image-host needs at least one host name.");
  return { allow };
}

function enumFlag<T extends string>(args: ParsedArgs, name: string, values: readonly T[]): T | undefined {
  const value = stringFlag(args, name);
  if (value === undefined) return undefined;
  if ((values as readonly string[]).includes(value)) return value as T;
  throw new Error(`--${name} must be one of: ${values.join(", ")}. Received: ${value}`);
}

function numberFlag(
  args: ParsedArgs,
  name: string,
  fallback: number,
  options: { integer?: boolean; minimum?: number } = {},
): number {
  const raw = stringFlag(args, name);
  if (raw === undefined) return fallback;
  const value = options.integer ? Number.parseInt(raw, 10) : Number.parseFloat(raw);
  if (!Number.isFinite(value) || (options.integer && !Number.isInteger(value))) {
    throw new Error(`--${name} must be ${options.integer ? "an integer" : "a number"}. Received: ${raw}`);
  }
  if (options.minimum !== undefined && value < options.minimum) {
    throw new Error(`--${name} must be at least ${options.minimum}. Received: ${raw}`);
  }
  return value;
}

const usage = [
  "preview [deck.tsx] [--port 4141] [--host 127.0.0.1] [--layout static|yoga] [--text skia|heuristic] [--cwd <asset-root>]",
  "dev [deck.tsx]     (alias of preview)",
  "build [deck.tsx] [--out <directory>] [--name deck] [--layout static|yoga] [--text skia|heuristic] [--allow-errors] [--frames] [--cwd <asset-root>] [--allow-image-host <host,...>]",
  "lint [deck.tsx] [--layout static|yoga] [--text skia|heuristic] [--allow-image-host <host,...>]",
  "inspect <deck.manifest.json>",
  "source <deck.tsx> [--out deckspec.json]    Export the canonical DeckSpec",
  "patch <deckspec.json> <patch.json>    Print the revised document and inverse as JSON",
  "guide [components|authoring|editing|theming|typography|example|illustration|capabilities]    Read the installed agent guide",
  "guide components [name]    List components or print a TSX deck",
  "add --list    List source templates and themes",
  "snapshot <deck.tsx> --out <deck.layout.json> [--precision 2]",
  "diff <before.layout.json> <after.layout.json> [--tolerance 0.5]",
  "add <item> [--registry registry/registry.json] [--root .] [--overwrite] [--dry-run]",
  "registry validate <registry.json>",
  "init [directory] [--template <name>] [--force]",
  "init --list    Browse the bundled deck templates",
  "mcp",
];

function help(command?: string): void {
  const selected = usage.filter(
    (line) => !command || line.split(" ")[0] === command || (command === "dev" && line.startsWith("preview ")),
  );
  if (!selected.length) throw new Error(`Unknown command "${command}". Run pptx-ui --help to see all commands.`);
  const lines = [`PPTX UI ${CLI_VERSION}`, ""];
  if (!command || command === "init")
    lines.push(
      "Start a project",
      "  pptx-ui init my-deck --template swiss",
      "  Omit --template for a two-slide starter.",
      "",
    );
  if (!command || ["build", "preview", "dev", "lint"].includes(command))
    lines.push("In a project, dev, lint and build use deck.tsx by default. Build writes to dist/.", "");
  lines.push("Usage", ...selected.map((line) => "  pptx-ui " + line));
  if (!command)
    lines.push(
      "",
      "Global options",
      "  -h, --help       Show help for a command",
      "  -v, --version    Print the CLI version",
      "  --verbose        Include stack traces on failure",
    );
  console.log(lines.join("\n"));
}

async function deckPath(args: ParsedArgs): Promise<string> {
  if (args.positional.length > 1) throw new Error(`Expected one deck. Example: pptx-ui ${args.command} deck.tsx`);
  if (args.positional[0]) return args.positional[0];
  try {
    await access("deck.tsx");
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
    throw new Error(
      `No deck.tsx in ${process.cwd()}. Pass a file with pptx-ui ${args.command} slides.tsx or start with pptx-ui init my-deck.`,
    );
  }
  return "deck.tsx";
}

async function main(): Promise<void> {
  const args = parse(process.argv.slice(2));
  if (!args.command || args.flags.has("help") || args.command === "help") {
    help(args.command === "help" ? args.positional[0] : args.command);
    return;
  }
  if (args.flags.has("template") && args.command !== "init")
    throw new Error("Use --template with pptx-ui init <directory>.");
  if (args.flags.has("list") && args.command !== "init" && args.command !== "add")
    throw new Error("Use pptx-ui init --list or pptx-ui add --list.");
  if (args.command === "version") {
    console.log(CLI_VERSION);
    return;
  }

  if (args.command === "guide") {
    const { guideTopics, isGuideTopic, readGuide } = await import("pptx-ui/guide");
    const [topic = "index", component] = args.positional;
    if (args.positional.length > (topic === "components" ? 2 : 1) || !isGuideTopic(topic)) {
      throw new Error(`Usage: pptx-ui guide [${guideTopics.join("|")}]`);
    }
    process.stdout.write(await readGuide(topic, component));
    return;
  }

  if (args.command === "patch") {
    const [sourcePath, patchPath] = args.positional;
    if (!sourcePath || !patchPath || args.positional.length !== 2 || args.flags.size) {
      throw new Error("Usage: pptx-ui patch <deckspec.json> <patch.json> > applied.json");
    }
    const { applyDeckPatch, isDeckSpec } = await import("@pptx-ui/core");
    const spec = JSON.parse(await readFile(sourcePath, "utf8"));
    if (!isDeckSpec(spec)) throw new Error("Expected a DeckSpec. Export the authored deck with pptx-ui source.");
    const patch = JSON.parse(await readFile(patchPath, "utf8"));
    if (typeof patch?.baseRevision !== "string" || !patch.baseRevision.trim()) {
      throw new Error("Set patch.baseRevision to the revision from the inspected DeckSpec.");
    }
    const { document, inverse } = applyDeckPatch(spec, patch);
    process.stdout.write(JSON.stringify({ document, inverse }, null, 2) + "\n");
    return;
  }

  if (args.command === "source") {
    const [path] = args.positional;
    if (!path || args.positional.length !== 1)
      throw new Error("Usage: pptx-ui source <deck.tsx> [--out deckspec.json]");
    const out = args.flags.get("out");
    if (out !== undefined && (typeof out !== "string" || !out.toLowerCase().endsWith(".json"))) {
      throw new Error("--out requires a .json output path.");
    }
    const { loadDeckModule } = await import("./source-loader.js");
    const { toDeckSpec } = await import("@pptx-ui/core");
    const json = JSON.stringify(toDeckSpec(await loadDeckModule(path)), null, 2) + "\n";
    if (out === undefined) process.stdout.write(json);
    else {
      await mkdir(dirname(resolve(out)), { recursive: true });
      await writeFile(out, json, "utf8");
    }
    return;
  }

  if (args.command === "mcp") {
    const [{ startMcpStdioServer }, { DeckSourceLoader }] = await Promise.all([
      import("@pptx-ui/mcp"),
      import("./source-loader.js"),
    ]);
    const loader = new DeckSourceLoader();
    startMcpStdioServer({ loadSource: (path, onSource, root) => loader.load(path, onSource, root) });
    return;
  }

  const {
    DeckBuildError,
    addRegistryItem,
    buildDeck,
    diffSnapshotFiles,
    inspectManifest,
    lintDeckModule,
    printDiagnostics,
    snapshotDeckModule,
    startDevServer,
    validateRegistry,
  } = await import("./index.js");
  if (args.command === "preview" || args.command === "dev") {
    const modulePath = await deckPath(args);
    const layout = enumFlag(args, "layout", ["static", "yoga"] as const);
    const text = enumFlag(args, "text", ["skia", "heuristic"] as const);
    const port = numberFlag(args, "port", 4141, { integer: true, minimum: 0 });
    const host = stringFlag(args, "host") ?? "127.0.0.1";
    const cwd = stringFlag(args, "cwd");
    const handle = await startDevServer({
      modulePath,
      host,
      port,
      ...(layout === undefined ? {} : { layout }),
      ...(text === undefined ? {} : { text }),
      strict: args.flags.has("strict"),
      ...(cwd === undefined ? {} : { cwd }),
    });
    console.log(`Preview: ${handle.url}`);
    console.log(`${handle.url}/deck.pptx · /manifest.json · /diagnostics.json · /layout.json`);
    let closing = false;
    const shutdown = (): void => {
      if (closing) return;
      closing = true;
      void handle.close().then(
        () => {
          process.exitCode = 0;
        },
        (error: unknown) => {
          console.error(error instanceof Error ? (error.stack ?? error.message) : String(error));
          process.exitCode = 1;
        },
      );
    };
    process.once("SIGINT", shutdown);
    process.once("SIGTERM", shutdown);
    return;
  }

  if (args.command === "build") {
    const modulePath = await deckPath(args);
    const outputDirectory = stringFlag(args, "out") ?? "dist";
    if (!outputDirectory.trim()) throw new Error("--out requires a directory.");
    const name = stringFlag(args, "name");
    const layout = enumFlag(args, "layout", ["static", "yoga"] as const);
    const text = enumFlag(args, "text", ["skia", "heuristic"] as const);
    const cwd = stringFlag(args, "cwd");
    const remoteImages = remoteImagesFlag(args);
    let result;
    try {
      result = await buildDeck({
        ...(remoteImages === undefined ? {} : { remoteImages }),
        modulePath,
        outputDirectory,
        ...(name === undefined ? {} : { name }),
        ...(layout === undefined ? {} : { layout }),
        ...(text === undefined ? {} : { text }),
        allowErrors: args.flags.has("allow-errors"),
        showFrames: args.flags.has("frames"),
        ...(cwd === undefined ? {} : { cwd }),
      });
    } catch (error) {
      if (!(error instanceof DeckBuildError)) throw error;
      printDiagnostics(error.compile);
      console.error(
        `Build stopped on errors; no .pptx was written.\nHTML: ${error.htmlPath}\nDiagnostics: ${error.diagnosticsPath}\nFix the errors, or pass --allow-errors to write the .pptx anyway.`,
      );
      process.exitCode = 1;
      return;
    }
    printDiagnostics(result.compile);
    console.log(
      `PPTX: ${result.pptxPath}\nHTML: ${result.htmlPath}\nDiagnostics: ${result.diagnosticsPath}\nLayout snapshot: ${result.layoutSnapshotPath}`,
    );
    return;
  }

  if (args.command === "lint") {
    const modulePath = await deckPath(args);
    const layout = enumFlag(args, "layout", ["static", "yoga"] as const);
    const text = enumFlag(args, "text", ["skia", "heuristic"] as const);
    const remoteImages = remoteImagesFlag(args);
    const result = await lintDeckModule(modulePath, {
      ...(remoteImages === undefined ? {} : { remoteImages }),
      ...(layout === undefined ? {} : { layout }),
      ...(text === undefined ? {} : { text }),
    });
    printDiagnostics(result);
    if (result.diagnostics.some((diagnostic) => diagnostic.severity === "error")) process.exitCode = 1;
    return;
  }

  if (args.command === "inspect") {
    const path = args.positional[0];
    if (!path) throw new Error("inspect requires <deck.manifest.json>.");
    console.log(JSON.stringify(await inspectManifest(path), null, 2));
    return;
  }

  if (args.command === "snapshot") {
    const modulePath = args.positional[0];
    const outputPath = stringFlag(args, "out");
    if (!modulePath || !outputPath) throw new Error("snapshot requires <deck.tsx> and --out <deck.layout.json>.");
    const layout = enumFlag(args, "layout", ["static", "yoga"] as const);
    const text = enumFlag(args, "text", ["skia", "heuristic"] as const);
    const precision = numberFlag(args, "precision", 2, { integer: true, minimum: 0 });
    const snapshot = await snapshotDeckModule(modulePath, outputPath, {
      ...(layout === undefined ? {} : { layout }),
      ...(text === undefined ? {} : { text }),
      precision,
    });
    console.log(`${snapshot.slides.length} slides → ${outputPath}`);
    return;
  }

  if (args.command === "diff") {
    const beforePath = args.positional[0];
    const afterPath = args.positional[1];
    if (!beforePath || !afterPath) throw new Error("diff requires <before.layout.json> <after.layout.json>.");
    const tolerance = numberFlag(args, "tolerance", 0.5, { minimum: 0 });
    const differences = await diffSnapshotFiles(beforePath, afterPath, tolerance);
    for (const difference of differences)
      console.log(
        `${difference.kind.padEnd(20)} ${difference.slideId ?? "deck"}${difference.nodeId ? `/${difference.nodeId}` : ""} · ${difference.message}`,
      );
    console.log(`${differences.length} semantic layout differences`);
    if (differences.length > 0) process.exitCode = 2;
    return;
  }

  if (args.command === "add") {
    const itemName = args.positional[0];
    if (args.flags.has("list")) {
      if (itemName) throw new Error("Use pptx-ui add --list without an item name.");
      const { loadRegistryIndex } = await import("./registry/index.js");
      const registry = await loadRegistryIndex(stringFlag(args, "registry") ?? (await defaultRegistryPath()));
      for (const item of registry.items) console.log(item.name, item.description ?? "");
      return;
    }
    if (!itemName) throw new Error("add requires a registry item name. Run pptx-ui add --list to see available items.");
    const result = await addRegistryItem({
      itemName,
      registryPath: stringFlag(args, "registry") ?? (await defaultRegistryPath()),
      projectRoot: stringFlag(args, "root") ?? process.cwd(),
      overwrite: args.flags.has("overwrite"),
      dryRun: args.flags.has("dry-run"),
    });
    for (const file of result.files) console.log(`${file.status.padEnd(9)} ${file.target}`);
    if (result.dependencies.length > 0) console.log(`dependencies: ${result.dependencies.join(", ")}`);
    if (result.devDependencies.length > 0) console.log(`devDependencies: ${result.devDependencies.join(", ")}`);
    console.log(`Installed registry items: ${result.items.join(" → ")}`);
    return;
  }

  if (args.command === "registry") {
    const action = args.positional[0];
    const path = args.positional[1];
    if (action !== "validate" || !path) throw new Error("registry usage: pptx-ui registry validate <registry.json>.");
    const result = await validateRegistry(path);
    console.log(`${result.name}: ${result.items} valid items · ${result.files} source files`);
    return;
  }
  if (args.command === "init") {
    const directory = args.positional[0] ?? "my-deck";
    const { scaffoldDeckProject, listTemplates } = await import("create-pptx-ui");
    if (args.flags.has("list")) {
      console.log(await listTemplates());
      return;
    }
    if (args.positional.length > 1) throw new Error("Usage: pptx-ui init <directory> [--template <name>]");
    const template = stringFlag(args, "template");
    const result = await scaffoldDeckProject({
      name: basename(resolve(directory)),
      ...(template === undefined ? {} : { template }),
      directory,
      ...(args.flags.has("force") ? { force: true } : {}),
    });
    for (const file of result.files) console.log(`created ${file}`);
    console.log(result.nextSteps);
    return;
  }

  throw new Error(`Unknown command "${args.command}". Run pptx-ui --help to see all commands.`);
}

async function printFailure(error: unknown): Promise<void> {
  const verbose = process.env.NODE_PPTX_UI_DEBUG !== undefined || process.argv.includes("--verbose");
  if (verbose) {
    console.error(error instanceof Error ? (error.stack ?? error.message) : String(error));
    return;
  }
  const preview = process.argv[2] === "preview" || process.argv[2] === "dev";
  if (preview) console.error("pptx-ui preview: the initial build failed.");
  const diagnostics =
    typeof error === "object" && error !== null && ("diagnostics" in error || "source" in error)
      ? (await import("./index.js")).previewErrorDiagnostics(error)
      : undefined;
  if (diagnostics === undefined) {
    const failure = error as NodeJS.ErrnoException | undefined;
    const message =
      failure?.code === "ENOENT" &&
      failure.path &&
      ["build", "lint", "preview", "dev"].includes(process.argv[2] ?? "") &&
      process.argv.slice(3).some((arg) => resolve(arg) === failure.path)
        ? `Cannot find "${failure.path}". Check the source path or run pptx-ui ${process.argv[2]} from the directory containing deck.tsx.`
        : error instanceof Error
          ? error.message
          : String(error);
    console.error(preview ? message.split("\n", 1)[0] : message);
  } else {
    for (const entry of diagnostics.slice(0, 10)) {
      const where =
        entry.file === undefined && entry.line === undefined
          ? ""
          : `${[entry.file ?? "", entry.line === undefined ? "" : `:${String(entry.line)}`].filter(Boolean).join("")}  `;
      console.error(`  ${where}${entry.message}`);
    }
    if (diagnostics.length > 10) console.error(`  … and ${String(diagnostics.length - 10)} more`);
  }
  if (preview) console.error("Fix the deck and rerun, or set NODE_PPTX_UI_DEBUG=1 for the full stack trace.");
}

main().catch(async (error: unknown) => {
  await printFailure(error);
  process.exitCode = 1;
});

/**
 * Like shadcn's CLI, `pptx-ui add <item>` needs no registry flag: a project's
 * own `registry/registry.json` wins, otherwise the registry this CLI ships
 * with is used.
 */
async function defaultRegistryPath(): Promise<string> {
  const local = resolve("registry/registry.json");
  const bundled = fileURLToPath(new URL("./registry/registry.json", import.meta.url));
  const sourceCatalog = fileURLToPath(new URL("../../../registry/registry.json", import.meta.url));
  if (local !== sourceCatalog) {
    try {
      await access(local);
      return local;
    } catch {
      // A consumer may use the catalog shipped with the CLI.
    }
  }
  return bundled;
}
