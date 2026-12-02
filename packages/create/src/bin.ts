#!/usr/bin/env node
import { basename, resolve } from "node:path";
import { scaffoldDeckProject } from "./index.js";

interface ParsedArgs {
  positional: string[];
  flags: Map<string, string | boolean>;
}

function parse(argv: readonly string[]): ParsedArgs {
  const positional: string[] = [];
  const flags = new Map<string, string | boolean>();
  for (let index = 0; index < argv.length; index += 1) {
    const token = argv[index] as string;
    if (token === "--force") {
      flags.set("force", true);
      continue;
    }
    if (token === "--help" || token === "-h") {
      flags.set("help", true);
      continue;
    }
    if (token.startsWith("--") && index + 1 < argv.length) {
      flags.set(token.slice(2), argv[index + 1] as string);
      index += 1;
      continue;
    }
    positional.push(token);
  }
  return { positional, flags };
}

function usage(): void {
  console.log(`create-pptx-ui <directory> [--force]

Scaffold a new PPTX UI deck project.

Options:
  --force    Overwrite existing files in the target directory
  -h, --help Show this help
`);
}

const args = parse(process.argv.slice(2));
if (args.flags.has("help")) {
  usage();
} else {
  const directory = args.positional[0];
  if (!directory) {
    usage();
    process.exitCode = 1;
  } else {
    try {
      const result = await scaffoldDeckProject({
        name: basename(resolve(directory)),
        directory,
        force: args.flags.has("force"),
      });
      for (const file of result.files) console.log(`created ${file}`);
      console.log(`Open ${resolve(directory, "README.md")} for install, preview and export commands.`);
    } catch (error) {
      console.error(error instanceof Error ? error.message : String(error));
      process.exitCode = 1;
    }
  }
}
