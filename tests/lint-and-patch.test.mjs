import test from "node:test";
import assert from "node:assert/strict";
import {
  applyDeckPatch,
  compile,
  computeDeckRevision,
  DECK_PATCH_SCHEMA_VERSION,
  normalizeDeck,
  serializeRawElement,
} from "@pptx-ui/core";
import { Box, Deck, Shape, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";

function patchSource() {
  return Deck({
    id: "deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "slide",
      style: { padding: 0 },
      children: Box({
        id: "content",
        style: { width: 300, height: 160 },
        children: Text({
          id: "title",
          role: "title",
          style: { width: 280, height: 42 },
          children: "Original title",
        }),
      }),
    }),
  });
}

test("agent patches are revision-checked, auditable and reversible", () => {
  const source = patchSource();
  const originalRevision = computeDeckRevision(source);
  const applied = applyDeckPatch(source, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "edit-title",
    baseRevision: originalRevision,
    actor: "test-agent",
    reason: "Make the takeaway explicit",
    operations: [
      { type: "set-text", targetId: "title", text: "Reliability improved with growth" },
      { type: "set-props", targetId: "content", props: { role: "primary-content" } },
    ],
  });

  assert.notEqual(applied.revision, originalRevision);
  assert.equal(applied.audit.length, 2);
  assert.equal(normalizeDeck(applied.root).slides[0].nodes[0].role, "primary-content");
  assert.equal(normalizeDeck(applied.root).slides[0].nodes[0].children[0].text, "Reliability improved with growth");

  const undone = applyDeckPatch(applied.root, applied.inverse);
  assert.equal(undone.revision, originalRevision);
  assert.equal(normalizeDeck(undone.root).slides[0].nodes[0].children[0].text, "Original title");

  assert.throws(
    () =>
      applyDeckPatch(source, {
        schemaVersion: DECK_PATCH_SCHEMA_VERSION,
        id: "stale",
        baseRevision: "fnv1a64:0000000000000000",
        operations: [],
      }),
    /revision conflict/iu,
  );
});

test("a patch targeting an explicit ID does not affect an implicit neighbor", () => {
  const source = Deck({
    id: "neighbor-deck",
    children: Slide({
      id: "neighbor-slide",
      children: [Text({ id: "text-1", children: "Explicit original" }), Text({ children: "Implicit original" })],
    }),
  });
  const applied = applyDeckPatch(source, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "edit-explicit-neighbor",
    baseRevision: computeDeckRevision(source),
    operations: [{ type: "set-text", targetId: "text-1", text: "Explicit changed" }],
  });
  const nodes = normalizeDeck(applied.root).slides[0].nodes;

  assert.deepEqual(
    nodes.map((node) => node.id),
    ["text-1", "neighbor-slide/text-1"],
  );
  assert.deepEqual(
    nodes.map((node) => node.text),
    ["Explicit changed", "Implicit original"],
  );
});

test("remove and insert operations generate an exact undo patch", () => {
  const source = patchSource();
  const originalRevision = computeDeckRevision(source);
  const removed = applyDeckPatch(source, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "remove-title",
    baseRevision: originalRevision,
    operations: [{ type: "remove-node", targetId: "title" }],
  });
  assert.equal(normalizeDeck(removed.root).slides[0].nodes[0].children.length, 0);
  const restored = applyDeckPatch(removed.root, removed.inverse);
  assert.equal(restored.revision, originalRevision);
});

test("serialized agent patch nodes survive a JSON round trip", () => {
  const source = patchSource();
  const replacement = Text({
    id: "title",
    role: "title",
    style: { width: 280, height: 42 },
    children: "Serialized replacement",
  });
  const envelope = {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "serialized-replacement",
    baseRevision: computeDeckRevision(source),
    operations: [
      {
        type: "replace-node",
        targetId: "title",
        node: serializeRawElement(replacement),
      },
    ],
  };
  const parsed = JSON.parse(JSON.stringify(envelope));
  const applied = applyDeckPatch(source, parsed);
  assert.equal(normalizeDeck(applied.root).slides[0].nodes[0].children[0].text, "Serialized replacement");

  const serializedUndo = JSON.parse(JSON.stringify(applied.inverse));
  const undone = applyDeckPatch(applied.root, serializedUndo);
  assert.equal(undone.revision, computeDeckRevision(source));
});

test("linting distinguishes accidental bleed from intentional decoration", () => {
  const make = (allowOutside) =>
    Deck({
      id: `bleed-${String(allowOutside)}`,
      layout: { width: 320, height: 180 },
      theme: { slide: { padding: 0 } },
      children: Slide({
        id: "bleed-slide",
        style: { padding: 0 },
        children: Shape({
          id: "decoration",
          kind: "ellipse",
          style: {
            position: "absolute",
            left: -30,
            top: -30,
            width: 80,
            height: 80,
            ...(allowOutside ? { allowOutside: true } : {}),
          },
        }),
      }),
    });
  const engine = new StaticLayoutEngine();
  const text = new HeuristicTextMeasurer();
  const unsafe = compile(make(false), { layoutEngine: engine, textMeasurer: text });
  const safe = compile(make(true), { layoutEngine: engine, textMeasurer: text });
  assert.ok(unsafe.diagnostics.some((diagnostic) => diagnostic.code === "layout/out-of-bounds"));
  assert.ok(!safe.diagnostics.some((diagnostic) => diagnostic.code === "layout/out-of-bounds"));
});

test("linting catches low-contrast semantic text", () => {
  const source = Deck({
    id: "contrast-deck",
    layout: { width: 320, height: 180 },
    theme: {
      slide: { padding: 0, background: "FFFFFF" },
      colors: { foreground: "EEEEEE" },
    },
    children: Slide({
      id: "contrast-slide",
      style: { padding: 0 },
      children: Text({
        id: "contrast-copy",
        role: "body",
        style: { width: 260, height: 40, color: "EEEEEE" },
        children: "This text is intentionally hard to read.",
      }),
    }),
  });
  const result = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  });
  assert.ok(result.diagnostics.some((diagnostic) => diagnostic.code === "a11y/low-contrast"));
});

test("contrast lint follows native paint order for text over a sibling shape", () => {
  const source = Deck({
    id: "paint-order-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0, background: "FFFFFF" } },
    children: Slide({
      id: "paint-order-slide",
      style: { padding: 0 },
      children: Box({
        id: "badge",
        style: { position: "relative", width: 100, height: 50, allowOverlap: true },
        children: [
          Shape({
            id: "badge-fill",
            kind: "ellipse",
            fill: "111827",
            style: { position: "absolute", left: 0, top: 0, width: 50, height: 50 },
          }),
          Text({
            id: "badge-copy",
            role: "label",
            style: {
              position: "absolute",
              left: 10,
              top: 14,
              width: 30,
              height: 18,
              color: "FFFFFF",
              textAlign: "center",
            },
            children: "A",
          }),
        ],
      }),
    }),
  });
  const result = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  });
  assert.ok(!result.diagnostics.some((diagnostic) => diagnostic.code === "a11y/low-contrast"));
});
