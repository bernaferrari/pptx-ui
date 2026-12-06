import test from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { createElement } from "react";
import {
  computeDeckRevision,
  createSourceMapSpec,
  isSourceMapSpec,
  toDeckSpec,
  toDeckSpecWithSourceMap,
  validateSourceMapSpec,
} from "@pptx-ui/core";
import { Deck, Slide, Text, jsxDEV } from "@pptx-ui/core/jsx";
import { Deck as ReactDeck, Slide as ReactSlide, Text as ReactText, renderReactTree } from "@pptx-ui/react";

const fileHash = createHash("sha256").update("fixture source").digest("hex");

function directDeck(file = "slides/deck.tsx") {
  return Deck({
    id: "mapped-deck",
    children: Slide({
      id: "mapped-slide",
      children: Text({
        id: "mapped-title",
        source: { file, line: 8, column: 5, endLine: 8, endColumn: 42, fileHash },
        children: "Mapped title",
      }),
    }),
  });
}

test("SourceMapSpec is a portable revision-keyed sidecar and does not affect semantic hashing", () => {
  const first = directDeck("/project/slides/deck.tsx");
  const second = directDeck("/moved/slides/deck.tsx");
  assert.equal(computeDeckRevision(first), computeDeckRevision(second));

  const mapped = toDeckSpecWithSourceMap(first, { projectRoot: "/project", source: "jsx" });
  assert.equal(mapped.sourceMap.format, "pptx-ui-source-map/v1");
  assert.equal(mapped.sourceMap.deckRevision, mapped.document.provenance.revision);
  assert.equal(mapped.sourceMap.sources["mapped-title"].authored.file, "slides/deck.tsx");
  assert.equal(mapped.sourceMap.sources["mapped-title"].authored.fileHash, fileHash);
  assert.equal(Object.hasOwn(mapped.sourceMap.sources, "text-1"), false);
  assert.equal(isSourceMapSpec(JSON.parse(JSON.stringify(mapped.sourceMap))), true);
  validateSourceMapSpec(JSON.parse(JSON.stringify(mapped.sourceMap)), mapped.document);
});

test("component invocation and expanded primitive locations remain distinct", () => {
  function Card({ id }) {
    return jsxDEV("text", { id, children: "Inside component" }, undefined, false, {
      fileName: "src/card.tsx",
      lineNumber: 4,
      columnNumber: 3,
    });
  }
  const expanded = jsxDEV(Card, { id: "component-title" }, undefined, false, {
    fileName: "src/deck.tsx",
    lineNumber: 12,
    columnNumber: 7,
  });
  const root = Deck({ id: "component-deck", children: Slide({ id: "component-slide", children: expanded }) });
  const document = toDeckSpec(root);
  const map = createSourceMapSpec(root, document.provenance.revision, {
    fileHashes: { "src/card.tsx": fileHash, "src/deck.tsx": fileHash },
  });
  assert.deepEqual(map.sources["component-title"].authored, {
    file: "src/card.tsx",
    startLine: 4,
    startColumn: 3,
    kind: "primitive",
    fileHash,
  });
  assert.deepEqual(map.sources["component-title"].invocation, {
    file: "src/deck.tsx",
    startLine: 12,
    startColumn: 7,
    kind: "component-invocation",
    fileHash,
    component: "Card",
  });
});

test("plain React authoring preserves explicit primitive source metadata", () => {
  const tree = {
    type: ReactDeck,
    props: {
      id: "react-map-deck",
      children: {
        type: ReactSlide,
        props: {
          id: "react-map-slide",
          children: {
            type: ReactText,
            _source: { fileName: "src/react-deck.tsx", lineNumber: 9, columnNumber: 4 },
            props: { id: "react-map-title", children: "React mapping" },
          },
        },
      },
    },
  };
  const root = renderReactTree(tree);
  const document = toDeckSpec(root);
  const map = createSourceMapSpec(root, document.provenance.revision, {
    fileHashes: { "src/react-deck.tsx": fileHash },
  });
  assert.equal(map.sources["react-map-title"].authored.file, "src/react-deck.tsx");
  assert.equal(map.sources["react-map-title"].authored.startLine, 9);
});

test("real React component calls keep invocation provenance separate", () => {
  function ReactCard({ id }) {
    return createElement(ReactText, { id }, "React component");
  }
  const invocationSource = { file: "src/react-components.tsx", line: 17, column: 6, fileHash };
  const root = renderReactTree(
    createElement(
      ReactDeck,
      { id: "real-react-deck" },
      createElement(
        ReactSlide,
        { id: "real-react-slide" },
        createElement(ReactCard, { id: "real-react-title", source: invocationSource }),
      ),
    ),
  );
  const document = toDeckSpec(root);
  const map = createSourceMapSpec(root, document.provenance.revision);
  assert.equal(map.sources["real-react-title"].authored, undefined);
  assert.deepEqual(map.sources["real-react-title"].invocation, {
    file: "src/react-components.tsx",
    startLine: 17,
    startColumn: 6,
    kind: "component-invocation",
    fileHash,
    component: "ReactCard",
  });
});

test("source maps reject absolute portable paths, invalid hashes and missing nodes", () => {
  const root = directDeck("/outside/deck.tsx");
  const document = toDeckSpec(root);
  assert.throws(
    () => createSourceMapSpec(root, document.provenance.revision, { projectRoot: "/project" }),
    /outside projectRoot/u,
  );
  const bad = JSON.parse(JSON.stringify(createSourceMapSpec(directDeck(), document.provenance.revision)));
  bad.sources["mapped-title"].authored.fileHash = "not-a-hash";
  assert.equal(isSourceMapSpec(bad), false);
  const missing = JSON.parse(JSON.stringify(createSourceMapSpec(directDeck(), document.provenance.revision)));
  missing.sources.ghost = missing.sources["mapped-title"];
  assert.throws(() => validateSourceMapSpec(missing, document), /missing DeckSpec node/u);
});
