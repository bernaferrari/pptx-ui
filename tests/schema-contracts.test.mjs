import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import {
  applyDeckPatch,
  computeDeckRevision,
  deserializeRawElement,
  normalizeDeck,
  serializeRawElement,
} from "@pptx-ui/core";
import { Box, Chart, Deck, Slide, Table } from "@pptx-ui/jsx";

const schemaPath = fileURLToPath(new URL("../schemas/deck-patch.schema.json", import.meta.url));
const runtimePath = fileURLToPath(new URL("../packages/core/src/deckspec.ts", import.meta.url));
const schema = JSON.parse(readFileSync(schemaPath, "utf8"));

function runtimePrimitiveTypes() {
  const source = readFileSync(runtimePath, "utf8");
  const match = source.match(/const primitiveTypes = new Set<PrimitiveType>\(\[([\s\S]*?)\]\);/u);
  assert.ok(match, "could not find the canonical runtime primitive list");
  return [...match[1].matchAll(/"([^"]+)"/gu)].map((entry) => entry[1]);
}

function patchSource() {
  return Deck({
    id: "schema-contract-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "schema-contract-slide",
      style: { padding: 0 },
      children: Box({
        id: "schema-contract-content",
        style: { width: 300, height: 160 },
        children: [],
      }),
    }),
  });
}

test("deck patch schema stays aligned with the canonical runtime primitive set", () => {
  const schemaTypes = schema.$defs.rawNode.properties.type.enum;
  assert.deepEqual(schemaTypes, runtimePrimitiveTypes());
});

test("serialized table and chart nodes are accepted by the patch protocol", () => {
  const source = patchSource();
  const table = Table({
    id: "schema-contract-table",
    columns: [{ header: "Metric" }, { header: "Value" }],
    rows: [["Growth", "42%"]],
  });
  const chart = Chart({
    id: "schema-contract-chart",
    categories: ["Q1", "Q2"],
    series: [{ name: "Revenue", values: [12, 18] }],
  });
  const tablePayload = JSON.parse(JSON.stringify(serializeRawElement(table)));
  const chartPayload = JSON.parse(JSON.stringify(serializeRawElement(chart)));

  assert.equal(deserializeRawElement(tablePayload).type, "table");
  assert.equal(deserializeRawElement(chartPayload).type, "chart");

  const applied = applyDeckPatch(source, {
    schemaVersion: 1,
    id: "insert-native-objects",
    baseRevision: computeDeckRevision(source),
    operations: [
      {
        type: "insert-child",
        parentId: "schema-contract-content",
        index: 0,
        node: tablePayload,
      },
      {
        type: "insert-child",
        parentId: "schema-contract-content",
        index: 1,
        node: chartPayload,
      },
    ],
  });

  const content = normalizeDeck(applied.root).slides[0].nodes[0];
  assert.deepEqual(content.children.map((node) => node.type), ["table", "chart"]);
  assert.equal(content.children[0].table?.rows[0][1].text, "42%");
  assert.deepEqual(content.children[1].chart?.categories, ["Q1", "Q2"]);
});
