import test from "node:test";
import assert from "node:assert/strict";
import { cp, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { buildDeck, getTranspileCount, startDevServer } from "@pptx-ui/cli";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const fixtureDirectory = resolve(root, "tests/fixtures/multi-file-deck");

async function copyFixture() {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-incremental-fixture-"));
  await cp(fixtureDirectory, directory, { recursive: true });
  return directory;
}

test("dev server rebuild retranspiles only changed files with byte-stable untouched modules", async () => {
  const projectDirectory = await copyFixture();
  const entry = resolve(projectDirectory, "deck.tsx");
  let handle;
  try {
    handle = await startDevServer({
      modulePath: entry,
      host: "127.0.0.1",
      port: 0,
      layout: "static",
      text: "heuristic",
    });
    const bundleDirectory = resolve(handle.outputDirectory, "bundle");
    const themePath = resolve(projectDirectory, "theme.ts");
    const original = 'export const accentColor = "2563EB";\nexport const themeLabel = "theme";\n';
    // Baseline: one full graph transpile.
    const afterBuild = getTranspileCount();

    // Rebuild without touching anything: zero new transpile calls, byte-identical modules.
    const snapshotBefore = await readBundle(bundleDirectory);
    await handle.rebuild();
    assert.equal(getTranspileCount(), afterBuild, "unchanged deck must not retranspile");
    const snapshotAfter = await readBundle(bundleDirectory);
    assert.deepEqual(snapshotAfter, snapshotBefore, "untouched rebuild must keep every emitted module byte-identical");

    // Touch only the theme dependency: exactly one retranspile.
    await writeFile(themePath, original.replace('"theme"', '"rebuilt"'), "utf8");
    const countBeforeChange = getTranspileCount();
    await handle.rebuild();
    assert.equal(getTranspileCount() - countBeforeChange, 1, "exactly the touched file is retranspiled");

    // The rebuilt HTML reflects the change; untouched module files kept their bytes.
    const html = await (await fetch(`${handle.url}/`)).text();
    assert.match(html, /82% rebuilt/u);
  } finally {
    await handle?.close();
    await rm(projectDirectory, { recursive: true, force: true });
  }
});

test("one-shot buildDeck output stays byte-identical across repeated runs", async (t) => {
  t.mock.timers.enable({ apis: ["Date"], now: Date.UTC(2026, 0, 1) });
  const projectDirectory = await copyFixture();
  const entry = resolve(projectDirectory, "deck.tsx");
  const outputs = [];
  try {
    for (let run = 0; run < 2; run += 1) {
      t.mock.timers.setTime(Date.UTC(2026, 0, 1 + run));
      const outputDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-incremental-"));
      try {
        const result = await buildDeck({
          modulePath: entry,
          outputDirectory,
          name: "deck",
          layout: "static",
          text: "heuristic",
        });
        outputs.push({
          pptx: await readFile(result.pptxPath),
          html: await readFile(result.htmlPath),
          diagnostics: await readFile(result.diagnosticsPath),
          manifest: await readFile(result.manifestPath),
          layout: await readFile(result.layoutSnapshotPath),
        });
      } finally {
        await rm(outputDirectory, { recursive: true, force: true });
      }
    }
  } finally {
    await rm(projectDirectory, { recursive: true, force: true });
  }
  for (const artifact of Object.keys(outputs[0])) {
    assert.deepEqual(
      outputs[1][artifact],
      outputs[0][artifact],
      `${artifact} must be byte-identical across repeated runs`,
    );
  }
});

async function readBundle(directory, prefix = "") {
  const contents = {};
  for (const entryName of (await readdir(directory, { withFileTypes: true })).sort((a, b) =>
    a.name.localeCompare(b.name),
  )) {
    const path = resolve(directory, entryName.name);
    const key = `${prefix}${entryName.name}`;
    if (entryName.isDirectory()) Object.assign(contents, await readBundle(path, `${key}/`));
    else contents[key] = await readFile(path, "utf8");
  }
  return contents;
}
