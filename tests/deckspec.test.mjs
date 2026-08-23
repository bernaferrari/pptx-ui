import test from "node:test";
import assert from "node:assert/strict";
import { createElement } from "react";
import {
  applyDeckPatch,
  compile,
  computeDeckRevision,
  DECK_PATCH_SCHEMA_VERSION,
  fromDeckSpec,
  isDeckSpec,
  serializeRawElement,
  toDeckSpec,
} from "@pptx-ui/core";
import { Box, Deck, Image, Notes, Shape, Slide, Text } from "@pptx-ui/jsx";
import {
  Deck as ReactDeck,
  Image as ReactImage,
  Slide as ReactSlide,
  Text as ReactText,
  renderReactDeck,
} from "@pptx-ui/react";
import { StaticLayoutEngine } from "@pptx-ui/layout";
import { HeuristicTextMeasurer } from "@pptx-ui/text";
import { renderPresentation } from "@pptx-ui/node";
import { mkdtemp } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

function sharedDeck(title) {
  return Deck({
    id: "shared-deck",
    title: "Shared",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "shared-slide",
      style: { padding: 0 },
      children: [
        Text({
          id: "shared-title",
          role: "title",
          style: { width: 280, height: 42 },
          children: title,
        }),
        Image({
          id: "shared-mark",
          src: "assets/mark.svg",
          alt: "Mark",
          exportAs: "safe-raster",
          style: { width: 40, height: 40 },
        }),
      ],
    }),
  });
}

test("DeckSpec is JSON-safe, separates structure/data/assets/provenance, and compiles", () => {
  const source = sharedDeck("Native editable output");
  const document = toDeckSpec(source, { source: "jsx" });

  assert.equal(isDeckSpec(document), true);
  assert.equal(document.format, "pptx-ui-deckspec/v1");
  assert.equal(document.schemaVersion, 1);
  assert.equal(document.structure.rootId, "shared-deck");
  assert.equal(document.structure.nodes["shared-title"].type, "text");
  assert.equal(document.data["shared-title"], "Native editable output");
  assert.equal(document.assets["shared-mark"].src, "assets/mark.svg");
  assert.equal(document.provenance.source, "jsx");
  assert.match(document.provenance.revision, /^fnv1a64:/u);

  const json = JSON.parse(JSON.stringify(document));
  assert.equal(isDeckSpec(json), true);
  assert.deepEqual(json.structure, document.structure);
  assert.deepEqual(json.data, document.data);
  assert.deepEqual(json.assets, document.assets);
  assert.deepEqual(json.provenance, document.provenance);
  assert.equal(JSON.stringify(json).includes("Symbol("), false);

  const restored = fromDeckSpec(json);
  assert.equal(computeDeckRevision(restored), document.provenance.revision);

  const compiled = compile(json, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  assert.equal(compiled.stats.slideCount, 1);
  assert.equal(compiled.deck.slides[0].id, "shared-slide");
  assert.equal(compiled.deck.sourceRevision, document.provenance.revision);
});

test("JSX and React authoring paths emit equivalent DeckSpec documents", () => {
  const jsxDocument = toDeckSpec(sharedDeck("Hello from both runtimes"), { source: "jsx" });
  const reactDocument = renderReactDeck(createElement(
    ReactDeck,
    { id: "shared-deck", title: "Shared", layout: { width: 320, height: 180 }, theme: { slide: { padding: 0 } } },
    createElement(
      ReactSlide,
      { id: "shared-slide", style: { padding: 0 } },
      createElement(ReactText, { id: "shared-title", role: "title", style: { width: 280, height: 42 } }, "Hello from both runtimes"),
      createElement(ReactImage, {
        id: "shared-mark",
        src: "assets/mark.svg",
        alt: "Mark",
        exportAs: "safe-raster",
        style: { width: 40, height: 40 },
      }),
    ),
  ));

  assert.equal(jsxDocument.data["shared-title"], reactDocument.data["shared-title"]);
  assert.equal(jsxDocument.structure.rootId, reactDocument.structure.rootId);
  assert.deepEqual(jsxDocument.structure.nodes["shared-slide"].childIds, reactDocument.structure.nodes["shared-slide"].childIds);
});

test("DeckSpec rejects semantic children inside Text and Notes instead of discarding them", () => {
  const invalidText = Deck({
    id: "invalid-text-deck",
    children: Slide({
      id: "invalid-text-slide",
      children: Text({
        id: "invalid-text",
        source: { file: "decks/invalid.tsx", line: 12, column: 5 },
        children: Shape({ id: "lost-shape", shape: "rect" }),
      }),
    }),
  });
  assert.throws(
    () => toDeckSpec(invalidText),
    (error) => error?.name === "AuthoringError"
      && /Text elements may only contain strings or numbers\./u.test(error.message)
      && /decks\/invalid\.tsx:12/u.test(error.message)
      && /<Text id="invalid-text">/u.test(error.message),
  );

  const invalidNotes = Deck({
    id: "invalid-notes-deck",
    children: Slide({
      id: "invalid-notes-slide",
      children: Notes({
        id: "invalid-notes",
        children: Shape({ id: "lost-note-shape", shape: "rect" }),
      }),
    }),
  });
  assert.throws(
    () => toDeckSpec(invalidNotes),
    (error) => error?.name === "AuthoringError"
      && /<Notes id="invalid-notes">/u.test(error.message),
  );
});

test("DeckSpec retains valid nested text arrays and numeric children", () => {
  const document = toDeckSpec(Deck({
    id: "valid-text-deck",
    children: Slide({
      id: "valid-text-slide",
      children: [
        Text({ id: "valid-text", children: ["Count: ", [3, false, null], true] }),
        Notes({ id: "valid-notes", children: ["Page ", [4, undefined]] }),
      ],
    }),
  }));

  assert.equal(document.data["valid-text"], "Count: 3");
  assert.equal(document.data["valid-notes"], "Page 4");
});

test("serialized insert/replace patches apply to a DeckSpec and inverse restores revision", () => {
  const source = sharedDeck("Original title");
  const document = toDeckSpec(source);
  const replacement = Text({
    id: "shared-title",
    role: "title",
    style: { width: 280, height: 42 },
    children: "Patched title",
  });
  const envelope = {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "spec-replace",
    baseRevision: document.provenance.revision,
    operations: [{
      type: "replace-node",
      targetId: "shared-title",
      node: serializeRawElement(replacement),
    }],
  };
  const transported = JSON.parse(JSON.stringify(envelope));
  const applied = applyDeckPatch(document, transported);

  assert.ok(isDeckSpec(applied.document));
  assert.equal(applied.document.data["shared-title"], "Patched title");
  assert.notEqual(applied.revision, document.provenance.revision);

  const inserted = applyDeckPatch(applied.document, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "spec-insert",
    baseRevision: applied.document.provenance.revision,
    operations: [{
      type: "insert-child",
      parentId: "shared-slide",
      index: 1,
      node: serializeRawElement(Box({
        id: "note-box",
        children: Text({ id: "note-text", children: "Inserted" }),
      })),
    }],
  });
  assert.ok(inserted.document.structure.nodes["note-box"]);
  assert.equal(inserted.document.data["note-text"], "Inserted");

  const undoneInsert = applyDeckPatch(inserted.document, JSON.parse(JSON.stringify(inserted.inverse)));
  assert.equal(undoneInsert.revision, applied.revision);
  const undoneReplace = applyDeckPatch(undoneInsert.root, JSON.parse(JSON.stringify(applied.inverse)));
  assert.equal(undoneReplace.revision, document.provenance.revision);
  assert.equal(undoneReplace.document.data["shared-title"], "Original title");
});

test("the Node facade compiles a DeckSpec without extra package imports", async () => {
  const document = toDeckSpec(Deck({
    id: "facade-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "facade-slide",
      style: { padding: 0 },
      children: Text({ id: "facade-title", children: "Facade compile" }),
    }),
  }));
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-spec-"));
  const result = await renderPresentation(document, {
    outputPath: join(dir, "deck.pptx"),
    layout: "static",
    text: "heuristic",
    lint: false,
    writeManifest: true,
  });
  assert.equal(result.compile.stats.slideCount, 1);
  assert.ok(result.outputPath.endsWith("deck.pptx"));
});
