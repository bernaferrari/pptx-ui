import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { PPTX_UI_ELEMENT } from "@pptx-ui/core";
import { loadDeckModule, startDevServer } from "@pptx-ui/cli";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const helloTsx = resolve(root, "examples/semantic-jsx/deck.tsx");
const bin = resolve(root, "packages/cli/dist/bin.js");

test("loadDeckModule compiles a source .tsx deck through the JSX runtime", async () => {
  const element = await loadDeckModule(helloTsx);
  assert.equal(element.$$typeof, PPTX_UI_ELEMENT);
  assert.equal(element.type, "deck");
  assert.equal(element.props.id, "hello");
  const slide = element.children[0];
  assert.equal(slide.type, "slide");
  const headline = slide.children[0];
  assert.equal(headline.props.id, "headline");
  assert.equal(headline.children[0], "Hello from PPTX UI");
});

test("loadDeckModule rejects relative TSX imports instead of silently dropping them", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-source-import-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const path = resolve(directory, "split.tsx");
  await writeFile(
    path,
    `/** @jsxImportSource @pptx-ui/core */\nimport { Deck } from "@pptx-ui/core/jsx";\nimport { extra } from "./extra.tsx";\nexport const deck = extra ?? Deck({ id: "split" });\n`,
    "utf8",
  );
  await assert.rejects(() => loadDeckModule(path), /one source file|compiled JavaScript|extra\.tsx/u);
});

test("pptx-ui preview is an alias of the live artifact server", () => {
  const help = execFileSync(process.execPath, [bin, "--help"], { encoding: "utf8" });
  assert.match(help, /pptx-ui preview \[deck\.(tsx|mjs)\]/u);
  assert.match(help, /pptx-ui preview/u);
});

test("startDevServer previews a .tsx module as real compiler HTML", async () => {
  const handle = await startDevServer({
    modulePath: helloTsx,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const htmlResponse = await fetch(`${handle.url}/`);
    const html = await htmlResponse.text();
    assert.equal(htmlResponse.status, 200);
    const start = html.trimStart().toLowerCase();
    assert.ok(start.startsWith("<!doctype html") || start.startsWith("<html"), html.slice(0, 80));
    assert.match(html, /Hello from PPTX UI/u);
    assert.match(html, /data-node-id="headline"/u);
    const pptx = await fetch(`${handle.url}/deck.pptx`);
    assert.equal(pptx.status, 200);
    const bytes = new Uint8Array(await pptx.arrayBuffer());
    assert.deepEqual([...bytes.subarray(0, 2)], [0x50, 0x4b]);
  } finally {
    await handle.close();
  }
});
