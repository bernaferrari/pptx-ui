import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, resolve } from "node:path";
import { applyDeckPatch, toDeckSpec } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { renderPresentationRun } from "pptx-ui/studio";

function sourceDocument() {
  return toDeckSpec(
    Deck({
      id: "studio-run-deck",
      layout: { width: 960, height: 540 },
      theme: { slide: { padding: 0 } },
      children: Slide({
        id: "studio-run-slide",
        style: { padding: 0 },
        children: Text({
          id: "studio-run-title",
          role: "title",
          style: { width: 700, height: 80 },
          children: "One canonical source",
        }),
      }),
    }),
    { source: "studio-artifact-test" },
  );
}

test("renderPresentationRun writes a fixed artifact set while preserving canonical source", async (t) => {
  const source = sourceDocument();
  const derived = applyDeckPatch(source, {
    schemaVersion: 1,
    id: "target-standard",
    baseRevision: source.provenance.revision,
    actor: "target-composer",
    reason: "Compile the standard target",
    operations: [
      {
        type: "set-props",
        targetId: "studio-run-deck",
        props: { layout: { width: 720, height: 540 } },
      },
    ],
  }).document;
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-studio-artifacts-"));
  t.after(() => rm(directory, { recursive: true, force: true }));

  const result = await renderPresentationRun(derived, {
    outputDirectory: directory,
    sourceDocument: source,
    layout: "static",
    text: "heuristic",
    strict: true,
  });

  assert.equal(result.sourceRevision, source.provenance.revision);
  assert.equal(result.compiledRevision, derived.provenance.revision);
  assert.deepEqual(result.artifacts.map((artifact) => artifact.kind).sort(), [
    "deckspec",
    "diagnostics",
    "html",
    "layout",
    "manifest",
    "pptx",
  ]);
  for (const artifact of result.artifacts) {
    assert.equal(dirname(artifact.path), directory);
    assert.ok(artifact.bytes > 0);
  }

  const persisted = JSON.parse(await readFile(resolve(directory, "document.pptx-ui.json"), "utf8"));
  assert.deepEqual(persisted, source);
  assert.notEqual(persisted.provenance.revision, derived.provenance.revision);
  const preview = await readFile(resolve(directory, "preview.html"), "utf8");
  assert.match(preview, /One canonical source/u);
  assert.match(preview, /font-family:&quot;[^&]+&quot;,Arial,sans-serif/u);
  assert.doesNotMatch(preview, /style="[^"]*font-family:"/u);
});
