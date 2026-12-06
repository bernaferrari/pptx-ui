import test from "node:test";
import assert from "node:assert/strict";
import { applyDeckPatch, compile, computeDeckRevision, DECK_PATCH_SCHEMA_VERSION } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import {
  assertNoDiagnostics,
  assertNoTextOverflow,
  createLayoutSnapshot,
  diffLayoutSnapshots,
  findLayoutNode,
} from "@pptx-ui/core/testing";

function compileSource(source: Parameters<typeof compile>[0]) {
  return compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
}

test("testing helpers produce deterministic semantic diffs", () => {
  const source = Deck({
    id: "snapshot-deck",
    layout: { width: 320, height: 180 },
    children: Slide({
      id: "snapshot-slide",
      children: Text({
        id: "snapshot-title",
        role: "title",
        style: { width: 260, height: 48 },
        children: "Original",
      }),
    }),
  });
  const before = compileSource(source);
  assertNoDiagnostics(before);
  assertNoTextOverflow(before.deck);
  assert.equal(findLayoutNode(before.deck, "snapshot-title")?.slideId, "snapshot-slide");

  const patched = applyDeckPatch(source, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "snapshot-edit",
    baseRevision: computeDeckRevision(source),
    operations: [{ type: "set-text", targetId: "snapshot-title", text: "Revised" }],
  });
  const after = compileSource(patched.root);
  const beforeSnapshot = createLayoutSnapshot(before.deck);
  const afterSnapshot = createLayoutSnapshot(after.deck);
  assert.deepEqual(beforeSnapshot.size, { width: 320, height: 180 });
  const differences = diffLayoutSnapshots(beforeSnapshot, afterSnapshot);
  assert.ok(
    differences.some((difference) => difference.kind === "text-changed" && difference.nodeId === "snapshot-title"),
  );
});
