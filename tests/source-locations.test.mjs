import test from "node:test";
import assert from "node:assert/strict";
import {
  compile,
  computeDeckRevision,
  formatDiagnostic,
  normalizeDeck,
  serializeRawElement,
  deserializeRawElement,
  toDeckSpec,
} from "@pptx-ui/core";
import { DeckBuildError, buildDeck, loadDeckModule } from "@pptx-ui/cli";
import { Deck, Slide, Text, jsxDEV } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { transformTailwindTree } from "@pptx-ui/core/tailwind";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const authoredSource = { file: "deck.tsx", line: 42, column: 3 };
const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const sourceFixture = resolve(root, "tests/fixtures/source-location-overflow.tsx");

function overflowDeck() {
  return Deck({
    id: "source-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "source-slide",
      style: { padding: 0 },
      children: Text({
        id: "tight-title",
        source: authoredSource,
        style: { width: 80, height: 8, fontSize: 20, overflow: "error" },
        children: "This title cannot fit",
      }),
    }),
  });
}

test("authored source survives normalize, layout and overflow diagnostics", () => {
  const source = overflowDeck();
  assert.deepEqual(source.children[0].children[0].source, authoredSource);

  const normalized = normalizeDeck(source);
  assert.deepEqual(normalized.slides[0].nodes[0].source, authoredSource);

  const compiled = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  });
  const node = compiled.deck.slides[0].nodes[0];
  assert.deepEqual(node.source, authoredSource);

  const overflow = compiled.diagnostics.find((item) => item.code === "text/overflow");
  assert.ok(overflow, "expected a text/overflow diagnostic");
  assert.deepEqual(overflow.source, authoredSource);
  assert.match(formatDiagnostic(overflow), /deck\.tsx:42/u);
});

test("jsxDEV attaches Babel source metadata to primitive elements", () => {
  const element = jsxDEV("text", { id: "dev-title", children: "Hello" }, undefined, false, {
    fileName: "slides/hero.tsx",
    lineNumber: 18,
    columnNumber: 5,
  });
  assert.deepEqual(element.source, { file: "slides/hero.tsx", line: 18, column: 5 });
  assert.equal("source" in element.props, false);
  assert.equal("__source" in element.props, false);
});

test("serialize and deserialize preserve source locations", () => {
  const text = overflowDeck().children[0].children[0];
  const transported = JSON.parse(JSON.stringify(serializeRawElement(text)));
  assert.deepEqual(transported.source, authoredSource);
  const restored = deserializeRawElement(transported);
  assert.deepEqual(restored.source, authoredSource);
});

test("Tailwind transforms preserve source and invocation provenance", () => {
  const source = jsxDEV(
    "text",
    { id: "tailwind-title", className: "text-foreground", children: "Hello" },
    undefined,
    false,
    { fileName: "slides/tailwind.tsx", lineNumber: 9, columnNumber: 7 },
  );
  const invocation = {
    component: "HeroTitle",
    source: { file: "slides/hero.tsx", line: 4, column: 2 },
  };
  const transformed = transformTailwindTree({ ...source, invocation });

  assert.deepEqual(transformed.source, source.source);
  assert.deepEqual(transformed.invocation, invocation);
  assert.equal("className" in transformed.props, false);
});

test("loadDeckModule emits portable exact locations through Tailwind and overflow diagnostics", async () => {
  const element = await loadDeckModule(sourceFixture);
  const slide = element.children[0];
  const text = slide.children[0];
  const expectedSource = {
    file: "tests/fixtures/source-location-overflow.tsx",
    line: 7,
    column: 5,
  };

  assert.deepEqual(text.source, expectedSource);
  assert.equal("className" in text.props, false);

  const compiled = compile(element, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  });
  const overflow = compiled.diagnostics.find((item) => item.code === "text/overflow");
  assert.ok(overflow, "expected a text/overflow diagnostic from the loaded TSX deck");
  assert.equal(overflow.nodeId, "cli-tight-title");
  assert.deepEqual(overflow.source, expectedSource);
  assert.match(
    formatDiagnostic(overflow),
    /tests\/fixtures\/source-location-overflow\.tsx:7.*<Text id="cli-tight-title">/u,
  );

  const document = toDeckSpec(element, { source: "tsx" });
  assert.equal(computeDeckRevision(element), document.provenance.revision);
  const portableOutput = JSON.stringify({ document, diagnostics: compiled.diagnostics });
  assert.equal(portableOutput.includes(root), false);
  assert.equal(portableOutput.includes(sourceFixture), false);
});

test("buildDeck writes only portable source locations to diagnostic sidecars", async () => {
  const outputDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-source-artifacts-"));
  try {
    const result = await buildDeck({
      modulePath: sourceFixture,
      outputDirectory,
      name: "source-location",
      layout: "static",
      text: "heuristic",
      allowErrors: true,
    });
    const diagnostics = await readFile(result.diagnosticsPath, "utf8");
    const manifest = await readFile(result.manifestPath, "utf8");
    const layout = await readFile(result.layoutSnapshotPath, "utf8");

    assert.match(diagnostics, /tests\/fixtures\/source-location-overflow\.tsx/u);
    assert.equal(`${diagnostics}${manifest}${layout}`.includes(root), false);
    assert.equal(`${diagnostics}${manifest}${layout}`.includes(sourceFixture), false);
  } finally {
    await rm(outputDirectory, { recursive: true, force: true });
  }
});

test("buildDeck stops on errors: writes the preview and diagnostics, never a .pptx", async () => {
  const outputDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-build-errors-"));
  try {
    const stalePptx = resolve(outputDirectory, "stopped.pptx");
    const staleManifest = resolve(outputDirectory, "stopped.manifest.json");
    await writeFile(stalePptx, "stale deck from an earlier build");
    await writeFile(staleManifest, "{}");
    const error = await buildDeck({
      modulePath: sourceFixture,
      outputDirectory,
      name: "stopped",
      layout: "static",
      text: "heuristic",
    }).then(
      () => assert.fail("expected the build to stop on the overflow error"),
      (reason) => reason,
    );
    assert.ok(error instanceof DeckBuildError);
    assert.match(error.message, /No \.pptx was written/u);
    assert.ok(error.compile.diagnostics.some((diagnostic) => diagnostic.code === "text/overflow"));
    assert.match(await readFile(error.htmlPath, "utf8"), /cli-tight-title/u);
    assert.match(await readFile(error.diagnosticsPath, "utf8"), /text\/overflow/u);
    await assert.rejects(readFile(stalePptx), { code: "ENOENT" });
    await assert.rejects(readFile(staleManifest), { code: "ENOENT" });
  } finally {
    await rm(outputDirectory, { recursive: true, force: true });
  }
});

test("pptx-ui build exits 1 on errors and --allow-errors writes the deck anyway", async () => {
  const { spawnSync } = await import("node:child_process");
  const bin = resolve(root, "packages/cli/dist/bin.js");
  const outputDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-build-errors-cli-"));
  try {
    const args = [bin, "build", sourceFixture, "--out", outputDirectory, "--layout", "static", "--text", "heuristic"];
    const stopped = spawnSync(process.execPath, args, { encoding: "utf8" });
    assert.equal(stopped.status, 1, stopped.stderr);
    assert.match(stopped.stderr, /no \.pptx was written/u);
    assert.match(stopped.stdout, /text\/overflow/u);

    const forced = spawnSync(process.execPath, [...args, "--allow-errors"], { encoding: "utf8" });
    assert.equal(forced.status, 0, forced.stderr);
    assert.match(forced.stdout, /PPTX: /u);
  } finally {
    await rm(outputDirectory, { recursive: true, force: true });
  }
});

test("loadDeckModule keeps portable JSX paths and UTF-16 columns for external source files", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-source-location-"));
  const outsidePath = resolve(directory, "outside-🎞.tsx");
  const deckLine = `const _jsxFileName = "author-owned"; /* 🎞 */ export const deck = <Deck id="outside-deck"><Slide id="outside-slide"><Text id="outside-title">{_jsxFileName}</Text></Slide></Deck>;`;

  try {
    await writeFile(
      resolve(directory, "tsconfig.json"),
      `// JSONC config\n{"compilerOptions": {"jsxImportSource": "@pptx-ui/core",},}\n`,
    );
    await writeFile(outsidePath, `import { Deck, Slide, Text } from "@pptx-ui/core/jsx";\n${deckLine}\n`);
    const element = await loadDeckModule(outsidePath);
    assert.equal(element.source?.file, basename(outsidePath));
    const title = element.children[0].children[0];
    assert.deepEqual(title.source, { file: basename(outsidePath), line: 2, column: deckLine.indexOf("<Text") + 1 });
    assert.deepEqual(title.children, ["author-owned"]);
    assert.equal(JSON.stringify(element).includes(directory), false);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});
