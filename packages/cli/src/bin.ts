#!/usr/bin/env node
import { access, mkdir, readFile, writeFile } from "node:fs/promises";
import { basename, dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { flagDefinitions, usage, commandSpecs } from "./commands.js";

const { version: CLI_VERSION } = JSON.parse(await readFile(new URL("../package.json", import.meta.url), "utf8")) as {
  version: string;
};

interface ParsedArgs {
  command?: string;
  positional: string[];
  flags: Map<string, string | boolean>;
}

function parse(argv: readonly string[]): ParsedArgs {
  const [command, ...rest] = argv[0] === "--json" ? [argv[1] ?? "help", "--json", ...argv.slice(2)] : argv;
  if (command === "--help" || command === "-h")
    return { command: "help", positional: [], flags: new Map(rest.includes("--json") ? [["json", true]] : []) };
  if (command === "--version" || command === "-v")
    return { command: "version", positional: [], flags: new Map(rest.includes("--json") ? [["json", true]] : []) };
  const { values, positionals } = parseArgs({
    args: rest,
    allowPositionals: true,
    options: flagDefinitions,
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
  const value = raw.trim() ? Number(raw) : NaN;
  if (!Number.isFinite(value) || (options.integer && !Number.isInteger(value))) {
    throw new Error(`--${name} must be ${options.integer ? "an integer" : "a number"}. Received: ${raw}`);
  }
  if (options.minimum !== undefined && value < options.minimum) {
    throw new Error(`--${name} must be at least ${options.minimum}. Received: ${raw}`);
  }
  return value;
}

let jsonMode = process.argv.slice(2).includes("--json");
function output(type: string, data: unknown, plain?: string): void {
  if (jsonMode) console.log(JSON.stringify({ apiVersion: 1, type, data }));
  else console.log(plain ?? JSON.stringify(data, null, 2));
}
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
      "  --json           Return a versioned response for one-shot commands",
    );
  if (jsonMode) return output("help", { lines });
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

async function authoring(args: ParsedArgs): Promise<boolean> {
  const command = args.command!;
  const flag = (key: string) => args.flags.has(key);
  const value = (key: string) => stringFlag(args, key);
  const [first] = args.positional;
  const show = (data: unknown, plain?: string) => {
    output(command, data, plain);
    return true;
  };
  if (command === "search" || command === "plan") {
    const query = args.positional.join(" ").trim();
    if (!query) throw new Error(`Describe the task. Try pptx-ui ${command} "quarterly board review".`);
    const { search, plan } = await import("pptx-ui/guide");
    if (command === "search") {
      const result = search(query, numberFlag(args, "limit", 8, { integer: true, minimum: 1 }));
      return show(
        result,
        result.results.map((r) => `${r.name} (${r.kind})  ${r.description}\n  ${r.command}`).join("\n\n") ||
          "No matches. Try a shorter phrase or pptx-ui component --list.",
      );
    }
    const result = plan(query);
    return show(
      result,
      [
        result.template.command,
        "",
        ...result.slides.map((s, i) => `${i + 1}. ${s.component}  ${s.intent}`),
        "",
        ...result.checks,
      ].join("\n"),
    );
  }
  if (command === "template" || command === "component") {
    if (args.positional.length > 1 || (first && flag("list")))
      throw new Error(`Usage: pptx-ui ${command} [name] or --list`);
    if (command === "template") {
      const { templateCatalog, templateSource } = await import("create-pptx-ui");
      if (first) {
        const source = await templateSource(first);
        return show({ name: first, source }, source.trimEnd());
      }
      const templates = await templateCatalog();
      return show({ templates }, templates.map((t) => t.name.padEnd(14) + t.description).join("\n"));
    }
    const { component, listComponents } = await import("pptx-ui/guide");
    const detail = enumFlag(args, "detail", ["brief", "compact", "full"] as const);
    if (!first) {
      const list = listComponents(detail);
      return show(
        list,
        !detail || detail === "brief"
          ? list.components.map((c) => c.name.padEnd(24) + c.description).join("\n")
          : undefined,
      );
    }
    const item = component(first, detail);
    return show(
      item,
      [
        item.description,
        item.import ?? `import { ${item.name} } from "pptx-ui";`,
        item.exportBehavior,
        item.required.length ? "Required props  " + item.required.join(", ") : "",
        ...Object.entries(item.props ?? {}).map(
          ([name, prop]) =>
            `  ${name}${prop.required ? "" : "?"}  ${prop.type}${prop.description ? "  " + prop.description : ""}`,
        ),
        ...(item.constraints ?? []),
        item.budget ? "Content budget  " + JSON.stringify(item.budget) : "",
        item.alternatives?.length ? "See also  " + item.alternatives.join(", ") : "",
        item.source ?? item.example ?? "",
        item.command,
      ]
        .filter(Boolean)
        .join("\n"),
    );
  }
  if (command === "doctor") {
    if (args.positional.length > 1 || (first && first !== "agents")) throw new Error("Usage: pptx-ui doctor [agents]");
    const { doctor } = await import("create-pptx-ui");
    const result = await doctor(resolve(value("root") ?? "."), first === "agents");
    if (!result.ok) process.exitCode = 1;
    return show(
      result,
      result.checks.map((c) => `[${c.status}] ${c.message}${c.fix ? "\n  " + c.fix : ""}`).join("\n"),
    );
  }
  // A template and a destination explicitly request a new deck with agent files.
  if (
    command === "init" &&
    first &&
    flag("template") &&
    (flag("agents") || flag("skill")) &&
    !["dry-run", "user", "remove", "list"].some(flag)
  )
    return false;
  if (command === "setup" || (command === "init" && ["agents", "skill", "user", "remove", "dry-run"].some(flag))) {
    if (
      args.positional.length > 1 ||
      (command === "setup" && first) ||
      flag("force") ||
      flag("list") ||
      flag("template") ||
      (flag("user") && (first || value("root")))
    )
      throw new Error("Choose one setup location. Use pptx-ui setup --root <directory> or --user.");
    if (command === "init" && !flag("agents") && !flag("skill"))
      throw new Error("Use pptx-ui setup --dry-run to preview instruction changes.");
    const { setupAgents } = await import("create-pptx-ui");
    const result = await setupAgents(resolve(value("root") ?? first ?? "."), {
      ...(flag("agents") ? { agents: true } : {}),
      ...(flag("skill") ? { skill: true } : {}),
      dryRun: flag("dry-run"),
      user: flag("user"),
      remove: flag("remove"),
    });
    return show(
      result,
      [result.dryRun ? "Dry run" : result.root, ...result.files.map((f) => f.action.padEnd(12) + f.path)].join("\n"),
    );
  }
  const sheet = (command === "preview" || command === "dev") && flag("contact-sheet");
  if (sheet && ["host", "port", "strict"].some(flag))
    throw new Error("Server options cannot be combined with --contact-sheet.");
  if (!sheet && ["dev", "preview"].includes(command) && (flag("page") || flag("out") || flag("frames")))
    throw new Error("Use --contact-sheet for a PNG preview.");
  if (
    !sheet &&
    command !== "review" &&
    command !== "suggest" &&
    command !== "audit" &&
    command !== "explain" &&
    command !== "fix"
  )
    return false;
  if (command === "fix" && !flag("dry-run"))
    throw new Error("Use pptx-ui fix --dry-run to propose semantic patches without changing source.");
  const path = await deckPath(args);
  const { loadDeckModule } = await import("./source-loader.js");
  const { compilePresentation } = await import("pptx-ui");
  const source = await loadDeckModule(path);
  const cwd = resolve(value("cwd") ?? dirname(path));
  const compiled = await compilePresentation(source, {
    cwd,
    layout: enumFlag(args, "layout", ["static", "yoga"] as const) ?? "yoga",
    text: enumFlag(args, "text", ["skia", "heuristic"] as const) ?? "skia",
  });
  if (sheet) {
    const { renderContactSheet } = await import("@pptx-ui/mcp/render-image");
    const page = numberFlag(args, "page", 1, { minimum: 1, integer: true });
    const target = resolve(value("out") ?? `dist/contact-sheet${page === 1 ? "" : "-" + page}.png`);
    if (!target.toLowerCase().endsWith(".png")) throw new Error("Contact sheets require a .png output path.");
    const { bytes, ...meta } = await renderContactSheet(compiled.deck, { cwd, page, showFrames: flag("frames") });
    await mkdir(dirname(target), { recursive: true });
    await writeFile(target, bytes);
    const approximations = meta.slides.flatMap((s) => s.approximations.map((a) => `${s.id}/${a.nodeId}  ${a.reason}`));
    return show(
      { ...meta, path: target, diagnostics: compiled.diagnostics },
      [`${target}  Page ${page} of ${meta.pages} · ${meta.total} visible slides`, ...approximations].join("\n"),
    );
  }
  const { reviewDeck } = await import("pptx-ui/node");
  const slide = value("slide"),
    node = value("node");
  const report = reviewDeck(compiled, command as import("pptx-ui/node").DeckReviewMode, {
    source,
    ...(slide ? { slide } : {}),
    ...(node ? { node } : {}),
  });
  return show(
    report,
    command === "fix" || command === "explain" || command === "audit"
      ? undefined
      : [
          `${report.summary.slideCount} slides · ${report.summary.errors} errors · ${report.summary.warnings} warnings`,
          ...report.findings.map(
            (f) =>
              `[${f.code}] ${f.slideId ?? "deck"}${f.nodeId ? "/" + f.nodeId : ""}  ${f.message}\n  ${f.suggestion}`,
          ),
        ].join("\n"),
  );
}

async function main(): Promise<void> {
  const args = parse(process.argv.slice(2));
  jsonMode = args.flags.delete("json");
  if (!args.command || args.flags.has("help") || args.command === "help") {
    help(args.command === "help" ? args.positional[0] : args.command);
    return;
  }
  if (args.flags.has("template") && args.command !== "init")
    throw new Error("Use --template with pptx-ui init <directory>.");
  const spec = commandSpecs().find((c) => c.name === args.command);
  if (!spec) throw new Error(`Unknown command "${args.command}". Run pptx-ui --help to see all commands.`);

  for (const key of args.flags.keys())
    if (!spec.flags.includes(key))
      throw new Error(`Unexpected --${key} for ${args.command}. Run pptx-ui ${args.command} --help.`);
  if (
    jsonMode &&
    (args.command === "mcp" || (["preview", "dev"].includes(args.command) && !args.flags.has("contact-sheet")))
  )
    throw new Error("Use --json with a one-shot command. For a preview use --contact-sheet.");
  if (await authoring(args)) return;
  if (args.command === "manifest") {
    const { listMcpTools } = await import("@pptx-ui/mcp");
    const manifest = {
      version: CLI_VERSION,
      commands: commandSpecs(),
      tools: listMcpTools().map((tool) => ({
        name: tool.name,
        description: tool.description,
        inputSchema: tool.inputSchema,
      })),
      envelope: { success: ["apiVersion", "type", "data"], failure: ["apiVersion", "error", "code", "suggestions"] },
      exitCodes: { 0: "success", 1: "error or failed check", 2: "layout differences" },
    };
    return output("manifest", manifest);
  }
  if (args.command === "version") {
    if (jsonMode) return output("version", { version: CLI_VERSION });
    console.log(CLI_VERSION);
    return;
  }

  if (args.command === "guide") {
    const { guideTopics, isGuideTopic, readGuide } = await import("pptx-ui/guide");
    const [topic = "index", component] = args.positional;
    if (args.positional.length > (topic === "components" ? 2 : 1) || !isGuideTopic(topic)) {
      throw new Error(`Usage: pptx-ui guide [${guideTopics.join("|")}]`);
    }
    const content = await readGuide(topic, component);
    if (jsonMode)
      return output(
        "guide",
        topic === "capabilities" ? { topic, catalog: JSON.parse(content) } : { topic, text: content },
      );
    process.stdout.write(content);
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
    if (jsonMode) return output("patch", { document, inverse });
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
    if (out === undefined && jsonMode) return output("source", JSON.parse(json));
    if (out === undefined) process.stdout.write(json);
    else {
      await mkdir(dirname(resolve(out)), { recursive: true });
      await writeFile(out, json, "utf8");
      if (jsonMode) return output("source", { path: out });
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
      if (jsonMode) throw error;
      printDiagnostics(error.compile);
      console.error(
        `Build stopped on errors; no .pptx was written.\nHTML: ${error.htmlPath}\nDiagnostics: ${error.diagnosticsPath}\nFix the errors, or pass --allow-errors to write the .pptx anyway.`,
      );
      process.exitCode = 1;
      return;
    }
    if (jsonMode) {
      const { compile, ...paths } = result;
      return output("build", { ...paths, stats: compile.stats, diagnostics: compile.diagnostics });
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
    if (!jsonMode) printDiagnostics(result);
    else output("lint", { stats: result.stats, diagnostics: result.diagnostics });
    if (result.diagnostics.some((diagnostic) => diagnostic.severity === "error")) process.exitCode = 1;
    return;
  }

  if (args.command === "inspect") {
    const path = args.positional[0];
    if (!path) throw new Error("inspect requires <deck.manifest.json>.");
    return output("inspect", await inspectManifest(path));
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
    if (jsonMode) return output("snapshot", { outputPath, slides: snapshot.slides.length });
    console.log(`${snapshot.slides.length} slides → ${outputPath}`);
    return;
  }

  if (args.command === "diff") {
    const beforePath = args.positional[0];
    const afterPath = args.positional[1];
    if (!beforePath || !afterPath) throw new Error("diff requires <before.layout.json> <after.layout.json>.");
    const tolerance = numberFlag(args, "tolerance", 0.5, { minimum: 0 });
    const differences = await diffSnapshotFiles(beforePath, afterPath, tolerance);
    if (jsonMode) {
      if (differences.length) process.exitCode = 2;
      return output("diff", { differences });
    }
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
      if (jsonMode) return output("add", { items: registry.items });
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
    if (jsonMode) return output("add", result);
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
    if (jsonMode) return output("registry", result);
    console.log(`${result.name}: ${result.items} valid items · ${result.files} source files`);
    return;
  }
  if (args.command === "init") {
    const directory = args.positional[0] ?? "my-deck";
    const { scaffoldDeckProject, listTemplates, templateCatalog } = await import("create-pptx-ui");
    if (args.flags.has("list")) {
      if (args.positional.length || args.flags.has("force") || args.flags.has("template"))
        throw new Error("Use pptx-ui init --list on its own.");
      if (jsonMode) return output("init", { templates: await templateCatalog() });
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
    const setup =
      args.flags.has("agents") || args.flags.has("skill")
        ? await (
            await import("create-pptx-ui")
          ).setupAgents(directory, { agents: args.flags.has("agents"), skill: args.flags.has("skill") })
        : undefined;
    if (jsonMode) return output("init", setup ? { ...result, setup } : result);
    for (const item of setup?.files ?? []) if (item.action !== "unchanged") console.log(item.action, item.path);
    for (const file of result.files) console.log(`created ${file}`);
    console.log(result.nextSteps);
    return;
  }

  throw new Error(`Unknown command "${args.command}". Run pptx-ui --help to see all commands.`);
}

async function printFailure(error: unknown): Promise<void> {
  if (jsonMode) {
    const message = error instanceof Error ? error.message : String(error);
    const command = process.argv[2] === "--json" ? process.argv[3] : process.argv[2];
    const code = message.startsWith("Unknown component")
      ? "UNKNOWN_COMPONENT"
      : message.startsWith("Unknown template")
        ? "UNKNOWN_TEMPLATE"
        : message.startsWith("Unknown command")
          ? "UNKNOWN_COMMAND"
          : error instanceof Error && "compile" in error
            ? "BUILD_FAILED"
            : ((error as NodeJS.ErrnoException)?.code ?? "INVALID_INPUT");
    const suggestions =
      code === "UNKNOWN_COMPONENT"
        ? (await import("pptx-ui/guide"))
            .search(message.match(/Unknown component "([^"]+)"/u)?.[1] ?? "component", 5)
            .results.filter((r) => r.kind === "component")
            .map((r) => r.name)
        : [
            code === "UNKNOWN_TEMPLATE"
              ? "pptx-ui init --list"
              : code === "BUILD_FAILED"
                ? "pptx-ui lint"
                : code === "UNKNOWN_COMMAND"
                  ? "pptx-ui --help"
                  : `pptx-ui ${command} --help`,
          ];
    const compile =
      error instanceof Error && "compile" in error
        ? (error.compile as import("@pptx-ui/core").CompileResult)
        : undefined;
    console.log(
      JSON.stringify({
        apiVersion: 1,
        code,
        error: message,
        suggestions: suggestions.length ? suggestions : ["pptx-ui component --list"],
        diagnostics: compile?.diagnostics ?? (error as { diagnostics?: unknown })?.diagnostics,
      }),
    );
    return;
  }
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
