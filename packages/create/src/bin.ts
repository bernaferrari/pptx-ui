#!/usr/bin/env node
import { basename, resolve } from "node:path";
import { parseArgs } from "node:util";
import { scaffoldDeckProject, listTemplates, setupAgents } from "./index.js";

function usage(): void {
  console.log(`create-pptx-ui <directory> [--template <name>] [--agents] [--skill] [--force]

Scaffold a new PPTX UI deck project.

Options:
  --list     List available templates
  --template Start with a template, e.g. --template swiss
  --agents   Set up project AGENTS.md and CLAUDE.md
  --skill    Install the project skill in .agents/skills/pptx-ui
  --force    Overwrite existing files in the target directory
  -h, --help Show this help
`);
}

try {
  const { values, positionals } = parseArgs({
    allowPositionals: true,
    options: {
      template: { type: "string" },
      agents: { type: "boolean", default: false },
      skill: { type: "boolean", default: false },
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
      if (values.agents || values.skill) {
        const setup = await setupAgents(directory, { agents: values.agents, skill: values.skill });
        for (const { path, action } of setup.files) if (action !== "unchanged") console.log(`${action} ${path}`);
      }
      console.log(result.nextSteps);
    }
  }
} catch (error) {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
}
