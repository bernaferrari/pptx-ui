#!/usr/bin/env node
import { basename, resolve } from "node:path";
import { parseArgs } from "node:util";
import { scaffoldDeckProject } from "./index.js";

function usage(): void {
  console.log(`create-pptx-ui <directory> [--force]

Scaffold a new PPTX UI deck project.

Options:
  --force    Overwrite existing files in the target directory
  -h, --help Show this help
`);
}

const { values, positionals } = parseArgs({
  allowPositionals: true,
  options: { help: { type: "boolean", short: "h" }, force: { type: "boolean", default: false } },
});
if (values.help) {
  usage();
} else {
  const directory = positionals[0];
  if (!directory) {
    usage();
    process.exitCode = 1;
  } else {
    try {
      const result = await scaffoldDeckProject({
        name: basename(resolve(directory)),
        directory,
        force: values.force,
      });
      for (const file of result.files) console.log(`created ${file}`);
      console.log(`Open ${resolve(directory, "README.md")} for install, preview and export commands.`);
    } catch (error) {
      console.error(error instanceof Error ? error.message : String(error));
      process.exitCode = 1;
    }
  }
}
