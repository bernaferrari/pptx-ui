export const flagDefinitions = {
  json: { type: "boolean" },
  agents: { type: "boolean" },
  skill: { type: "boolean" },
  user: { type: "boolean" },
  remove: { type: "boolean" },
  detail: { type: "string" },
  limit: { type: "string" },
  slide: { type: "string" },
  node: { type: "string" },
  "contact-sheet": { type: "boolean" },
  page: { type: "string" },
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
} as const;

export const usage = [
  "manifest",
  "search <query> [--limit 8]",
  "plan <brief>",
  "component [name] [--list] [--detail brief|compact|full]",
  "template [name] [--list]",
  "doctor [agents] [--root <directory>]",
  "setup [--agents] [--skill] [--user] [--remove] [--dry-run] [--root <directory>]",
  ...["review", "audit", "suggest", "explain", "fix"].map(
    (command) =>
      command +
      " [deck.tsx] [--slide <id>] [--node <id>] [--text skia|heuristic] [--layout yoga|static] [--cwd <asset-root>]" +
      (command === "fix" ? " --dry-run" : ""),
  ),
  "preview [deck.tsx] --contact-sheet [--page 1] [--out <sheet.png>] [--frames]",
  "init [directory] [--agents] [--skill] [--dry-run] [--user] [--remove]",
  "version",
  "help [command]",
  "preview [deck.tsx] [--strict] [--port 4141] [--host 127.0.0.1] [--layout static|yoga] [--text skia|heuristic] [--cwd <asset-root>]",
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
  "init <directory> --template <name> [--agents] [--skill]",
  "init --list    Browse the bundled deck templates",
  "mcp",
];

// One row per command. Alternatives describe flag-dependent responses.
const reviewFields = ["format", "mode", "revision", "summary", "slides", "findings", "patches"];
const sheetFields = ["page", "pages", "total", "slides", "path", "diagnostics"];
const responses: Record<string, string[][]> = {
  manifest: [["version", "commands", "tools", "envelope", "exitCodes"]],
  search: [["query", "total", "results"]],
  plan: [["query", "template", "slides", "checks"]],
  component: [
    ["name", "description", "intent", "required"],
    ["components", "total"],
  ],
  template: [["name", "source"], ["templates"]],
  doctor: [["root", "version", "checks", "ok"]],
  setup: [["root", "version", "dryRun", "files"]],
  review: [reviewFields],
  audit: [reviewFields],
  suggest: [[...reviewFields, "suggestions"]],
  explain: [reviewFields],
  fix: [[...reviewFields, "fixNote"]],
  preview: [sheetFields],
  dev: [sheetFields],
  build: [["pptxPath", "htmlPath", "manifestPath", "layoutSnapshotPath", "diagnosticsPath", "diagnostics", "stats"]],
  lint: [["stats", "diagnostics"]],
  source: [["format", "structure", "data", "provenance"], ["path"]],
  patch: [["document", "inverse"]],
  guide: [
    ["topic", "text"],
    ["topic", "catalog"],
  ],
  inspect: [[]],
  snapshot: [["outputPath", "slides"]],
  diff: [["differences"]],
  add: [["items"]],
  registry: [["name", "items", "files"]],
  init: [["files", "nextSteps"], ["templates"], ["files", "root", "dryRun"]],
  version: [["version"]],
  help: [["lines"]],
};

export function commandSpecs() {
  return [...new Set(usage.map((line) => line.split(" ")[0]!))].map((name) => {
    const forms = usage.filter(
      (line) => line.split(" ")[0] === name || (name === "dev" && line.startsWith("preview ")),
    );
    const flags = [
      ...new Set([...forms.join(" ").matchAll(/--([a-z-]+)/gu)].map((m) => m[1]!)),
      "verbose",
      "help",
      ...(name === "mcp" ? [] : ["json"]),
    ];
    return {
      name,
      forms,
      flags,
      options: Object.fromEntries(flags.map((key) => [key, flagDefinitions[key as keyof typeof flagDefinitions].type])),
      arguments: forms.map((form) => form.split("    ")[0]!.split(" --")[0]!.split(" [--")[0]!.split(" ").slice(1)),
      responseType: name,
      ...(responses[name]
        ? { responseSchema: { type: "object", anyOf: responses[name].map((required) => ({ required })) } }
        : {}),
      json: name === "mcp" ? false : name === "preview" || name === "dev" ? "contact-sheet" : true,
    };
  });
}
