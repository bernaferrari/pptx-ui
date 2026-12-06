import { rm } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { execFile } from "node:child_process";
import { promisify } from "node:util";

const run = promisify(execFile);
const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const output = resolve(root, "../pptx-ui-alpha-source.zip");
await rm(output, { force: true });
await run(
  "zip",
  [
    "-qr",
    output,
    ".",
    "-x",
    "node_modules/*",
    "*/node_modules/*",
    "website/dist/*",
    "website/playwright-report/*",
    "website/test-results/*",
    ".DS_Store",
    "*/.DS_Store",
    "packages/*/dist/*",
    "examples/*/dist/*",
    "artifacts/*",
    ".git/*",
    "*.tsbuildinfo",
  ],
  { cwd: root },
);
console.log(output);
