#!/usr/bin/env node
import { startMcpStdioServer } from "@pptx-ui/mcp";
import { addRegistryItem, buildDeck, diffSnapshotFiles, inspectManifest, lintDeckModule, printDiagnostics, snapshotDeckModule, startDevServer, validateRegistry } from "./index.js";

const CLI_VERSION = "0.0.0-alpha.3";

interface ParsedArgs {
  command?: string;
  positional: string[];
  flags: Map<string, string | boolean>;
}

function parse(argv: readonly string[]): ParsedArgs {
  const [command, ...rest] = argv;
  if (command === "--help" || command === "-h") return { command: "help", positional: [], flags: new Map() };
  if (command === "--version" || command === "-v") return { command: "version", positional: [], flags: new Map() };
  const positional: string[] = [];
  const flags = new Map<string, string | boolean>();
  for (let index = 0; index < rest.length; index += 1) {
    const value = rest[index];
    if (!value) continue;
    if (value === "-h") {
      flags.set("help", true);
      continue;
    }
    if (!value.startsWith("--")) {
      positional.push(value);
      continue;
    }
    const [rawKey, inline] = value.slice(2).split("=", 2);
    if (!rawKey) continue;
    if (inline !== undefined) {
      flags.set(rawKey, inline);
      continue;
    }
    const next = rest[index + 1];
    if (next && !next.startsWith("--")) {
      flags.set(rawKey, next);
      index += 1;
    } else {
      flags.set(rawKey, true);
    }
  }
  return { ...(command === undefined ? {} : { command }), positional, flags };
}

function stringFlag(args: ParsedArgs, name: string): string | undefined {
  const value = args.flags.get(name);
  return typeof value === "string" ? value : undefined;
}

function enumFlag<T extends string>(
  args: ParsedArgs,
  name: string,
  values: readonly T[],
): T | undefined {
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

function help(): void {
  console.log(`PPTX UI ${CLI_VERSION}\n\nUsage:\n  pptx-ui preview <deck.tsx> [--port 4141] [--host 127.0.0.1] [--layout static|yoga] [--text skia|heuristic] [--cwd <asset-root>]\n  pptx-ui dev <deck.tsx>     (alias of preview)\n  pptx-ui build <deck.tsx> --out <directory> [--name deck] [--layout static|yoga] [--text skia|heuristic] [--strict] [--frames] [--cwd <asset-root>]\n  pptx-ui lint <deck.tsx> [--layout static|yoga] [--text skia|heuristic]\n  pptx-ui inspect <deck.manifest.json>\n  pptx-ui snapshot <deck.tsx> --out <deck.layout.json> [--precision 2]\n  pptx-ui diff <before.layout.json> <after.layout.json> [--tolerance 0.5]\n  pptx-ui add <item> [--registry registry/registry.json] [--root .] [--overwrite] [--dry-run]\n  pptx-ui registry validate <registry.json>\n  pptx-ui mcp\n\nGlobal options:\n  -h, --help       Show this help\n  -v, --version    Print the CLI version\n`);
}

async function main(): Promise<void> {
  const args = parse(process.argv.slice(2));
  if (!args.command || args.flags.has("help") || args.command === "help") {
    help();
    return;
  }
  if (args.command === "version") {
    console.log(CLI_VERSION);
    return;
  }

  if (args.command === "preview" || args.command === "dev") {
    const modulePath = args.positional[0];
    if (!modulePath) throw new Error("preview requires <deck.tsx>.");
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
        () => { process.exitCode = 0; },
        (error: unknown) => {
          console.error(error instanceof Error ? error.stack ?? error.message : String(error));
          process.exitCode = 1;
        },
      );
    };
    process.once("SIGINT", shutdown);
    process.once("SIGTERM", shutdown);
    return;
  }

  if (args.command === "build") {
    const modulePath = args.positional[0];
    const outputDirectory = stringFlag(args, "out");
    if (!modulePath || !outputDirectory) throw new Error("build requires <deck.tsx> and --out <directory>.");
    const name = stringFlag(args, "name");
    const layout = enumFlag(args, "layout", ["static", "yoga"] as const);
    const text = enumFlag(args, "text", ["skia", "heuristic"] as const);
    const cwd = stringFlag(args, "cwd");
    const result = await buildDeck({
      modulePath,
      outputDirectory,
      ...(name === undefined ? {} : { name }),
      ...(layout === undefined ? {} : { layout }),
      ...(text === undefined ? {} : { text }),
      strict: args.flags.has("strict"),
      showFrames: args.flags.has("frames"),
      ...(cwd === undefined ? {} : { cwd }),
    });
    printDiagnostics(result.compile);
    console.log(`PPTX: ${result.pptxPath}\nHTML: ${result.htmlPath}\nDiagnostics: ${result.diagnosticsPath}\nLayout snapshot: ${result.layoutSnapshotPath}`);
    return;
  }

  if (args.command === "lint") {
    const modulePath = args.positional[0];
    if (!modulePath) throw new Error("lint requires <deck.tsx>.");
    const layout = enumFlag(args, "layout", ["static", "yoga"] as const);
    const text = enumFlag(args, "text", ["skia", "heuristic"] as const);
    const result = await lintDeckModule(modulePath, {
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
    for (const difference of differences) console.log(`${difference.kind.padEnd(20)} ${difference.slideId}${difference.nodeId ? `/${difference.nodeId}` : ""} · ${difference.message}`);
    console.log(`${differences.length} semantic layout differences`);
    if (differences.length > 0) process.exitCode = 2;
    return;
  }

  if (args.command === "add") {
    const itemName = args.positional[0];
    if (!itemName) throw new Error("add requires a registry item name.");
    const result = await addRegistryItem({
      itemName,
      registryPath: stringFlag(args, "registry") ?? "registry/registry.json",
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

  if (args.command === "mcp") {
    startMcpStdioServer();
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

  throw new Error(`Unknown command: ${args.command}`);
}

main().catch((error: unknown) => {
  console.error(error instanceof Error ? error.stack ?? error.message : String(error));
  process.exitCode = 1;
});
