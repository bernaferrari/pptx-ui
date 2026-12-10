import test from "node:test";
import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { readFileSync } from "node:fs";
import { promisify } from "node:util";

const run = promisify(execFile);
const stability = JSON.parse(readFileSync("api/stability.json", "utf8"));
const packages = ["core", "react", "pptx-ui", "cli", "mcp", "create"].map((directory) =>
  JSON.parse(readFileSync(`packages/${directory}/package.json`, "utf8")),
);
const reportFile = (name) => `api/${name.replace(/^@/u, "").replace("/", "__")}.api.md`;

test("every public subpath has exactly one stability tier", () => {
  for (const manifest of packages) {
    const tiers = stability[manifest.name] ?? {};
    const subpaths = Object.keys(manifest.exports ?? {});
    for (const subpath of subpaths) {
      assert.ok(
        ["stable", "experimental", "internal"].includes(tiers[subpath]),
        `${manifest.name} ${subpath} has no tier`,
      );
    }
    for (const subpath of Object.keys(tiers)) {
      assert.ok(subpaths.includes(subpath), `${manifest.name} tier for removed subpath ${subpath}`);
    }
  }
});

test("API reports list every runtime export and no phantom values", async () => {
  for (const manifest of packages) {
    if (manifest.name === "create-pptx-ui") continue; // a bin, no importable API
    const report = readFileSync(reportFile(manifest.name), "utf8");
    for (const section of report.split("\n## ").slice(1)) {
      const specifier = /^`([^`]+)`/u.exec(section)[1];
      if (/\.(md|txt|json|tsx)$/u.test(specifier)) continue;
      const listed = new Set([...section.matchAll(/^\| `([^`]+)` \|/gmu)].map((match) => match[1]));
      const module = await import(specifier);
      const missing = Object.keys(module).filter((name) => !listed.has(name));
      assert.deepEqual(missing, [], `${specifier} exports names its API report does not list`);
      const phantom = [...section.matchAll(/^\| `([^`]+)` \| (function|const|let|class|enum) \|/gmu)]
        .map((match) => match[1])
        .filter((name) => !(name in module));
      assert.deepEqual(phantom, [], `${specifier} report lists runtime values the module does not export`);
    }
  }
});

test("API reports are current", async () => {
  await run(process.execPath, ["scripts/api-report.ts", "--check"]);
});
