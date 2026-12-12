#!/usr/bin/env node
import { basename, resolve } from "node:path";
import { parseArgs } from "node:util";
import { scaffoldDeckProject, listTemplates } from "./index.js";

function usage(): void {
  console.log(`create-pptx-ui <directory> [--template <name>] [--force]

Scaffold a new PPTX UI deck project.

Options:
  --list     List available templates
  --template Start with a template, e.g. --template swiss
  --force    Overwrite existing files in the target directory
  -h, --help Show this help
`);
}

try {
  const { values, positionals } = parseArgs({
    allowPositionals: true,
    options: {
      template: { type: "string" },
      list: { type: "boolean" },
      help: { type: "boolean", short: "h" },
      force: { type: "boolean", default: false },
    },
  });
  if (values.help) {
    usage();
  } else if (values.list) {
    console.log(await listTemplates());
  } else {
    const directory = positionals[0];
    if (!directory || positionals.length !== 1) {
      usage();
      process.exitCode = 1;
    } else {
      const result = await scaffoldDeckProject({
        name: basename(resolve(directory)),
        directory,
        force: values.force,
        ...(values.template === undefined ? {} : { template: values.template }),
      });
      for (const file of result.files) console.log(`created ${file}`);
      console.log(result.nextSteps);
    }
  }
} catch (error) {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
}
