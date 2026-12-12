import test from "node:test";
import assert from "node:assert/strict";
import { applyDeckPatch, compile, DECK_PATCH_SCHEMA_VERSION, toDeckSpec } from "@pptx-ui/core";
import { Box, Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { YogaLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import { MetricGridSlide } from "pptx-ui/components";
import {
  composeDocumentForTarget,
  isTargetLayoutId,
  presentationTargets,
  studioStarterDeckSpec,
} from "pptx-ui/studio-protocol";
import { assertNoTextOverflow, createLayoutSnapshot } from "@pptx-ui/core/testing";

const targets = ["wide", "standard", "portrait"];
const measurer = new HeuristicTextMeasurer();
let yoga;

test.before(async () => {
  yoga = await YogaLayoutEngine.create();
});

function compileTarget(document) {
  return compile(document, { layoutEngine: yoga, textMeasurer: measurer, strict: false });
}

function layoutNode(nodes, id) {
  for (const node of nodes) {
    if (node.id === id) return node;
    const nested = layoutNode(node.children, id);
    if (nested) return nested;
  }
  return undefined;
}

function contentIds(document) {
  return Object.keys(document.structure.nodes)
    .filter((id) => !isTargetLayoutId(id))
    .sort();
}

test("the canonical starter derives clean deterministic documents for every fixed target", () => {
  const sourceBytes = JSON.stringify(studioStarterDeckSpec);
  const expectedIds = contentIds(composeDocumentForTarget(studioStarterDeckSpec, "wide").compiledDocument);

  for (const target of targets) {
    const first = composeDocumentForTarget(studioStarterDeckSpec, target);
    const second = composeDocumentForTarget(studioStarterDeckSpec, target);
    assert.equal(first.sourceRevision, studioStarterDeckSpec.provenance.revision);
    assert.equal(first.targetPatch.baseRevision, studioStarterDeckSpec.provenance.revision);
    assert.equal(first.diagnostics.length, 0);
    assert.deepEqual(contentIds(first.compiledDocument), expectedIds);
    assert.ok(first.targetPatch.operations.every((operation) => operation.type !== "set-text"));
    assert.equal(JSON.stringify(studioStarterDeckSpec), sourceBytes);

    const firstCompile = compileTarget(first.compiledDocument);
    const secondCompile = compileTarget(second.compiledDocument);
    const descriptor = presentationTargets[target];
    assert.deepEqual(firstCompile.deck.size, { width: descriptor.width, height: descriptor.height });
    assert.equal(firstCompile.diagnostics.filter((diagnostic) => diagnostic.severity === "error").length, 0);
    assert.equal(firstCompile.stats.overflowCount, 0);
    assertNoTextOverflow(firstCompile.deck);
    assert.deepEqual(createLayoutSnapshot(firstCompile.deck), createLayoutSnapshot(secondCompile.deck));
  }
});

test("every editable text leaf in the Studio starter has an explicit semantic id", () => {
  const textIds = Object.values(studioStarterDeckSpec.structure.nodes)
    .filter((node) => node.type === "text")
    .map((node) => node.id);
  assert.ok(textIds.length > 0);
  assert.ok(
    textIds.every((id) => !/^text-\d+$/u.test(id)),
    `anonymous text ids: ${textIds.filter((id) => /^text-\d+$/u.test(id)).join(", ")}`,
  );
});

test("portrait metric copy keeps an intentional 16 point rhythm between label and detail", () => {
  const portrait = compileTarget(composeDocumentForTarget(studioStarterDeckSpec, "portrait").compiledDocument);
  const slide = portrait.deck.slides[0];
  const label = layoutNode(slide.nodes, "studio-metrics--metric-revenue--label");
  const detail = layoutNode(slide.nodes, "studio-metrics--metric-revenue--detail");
  assert.ok(label);
  assert.ok(detail);
  assert.equal(detail.frame.y - (label.frame.y + label.frame.height), 16);
});

test("an authored section gap adapts proportionally across responsive targets", () => {
  const slide = studioStarterDeckSpec.structure.nodes["studio-metrics"];
  const source = applyDeckPatch(studioStarterDeckSpec, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "resize-section-gap",
    baseRevision: studioStarterDeckSpec.provenance.revision,
    operations: [{ type: "set-props", targetId: slide.id, props: { style: { ...slide.props.style, gap: 44 } } }],
  }).document;
  const expected = { wide: 44, standard: 32, portrait: 40 };
  for (const target of targets) {
    const compiled = composeDocumentForTarget(source, target).compiledDocument;
    assert.equal(compiled.structure.nodes["studio-metrics"].props.style.gap, expected[target]);
  }
});

test("metric content ids survive reorder while content budget violations fail consistently", () => {
  const metrics = [
    { id: "alpha", value: "1", label: "alpha", detail: "First" },
    { id: "beta", value: "2", label: "beta", detail: "Second" },
    { id: "gamma", value: "3", label: "gamma", detail: "Third" },
  ];
  const makeDocument = (items) =>
    toDeckSpec(
      Deck({
        id: "reorder-deck",
        layout: "wide",
        children: MetricGridSlide({
          id: "reorder",
          eyebrow: "TEST",
          title: "Reordering does not rename content.",
          metrics: items,
        }),
      }),
    );
  const before = makeDocument(metrics);
  const after = makeDocument([...metrics].reverse());
  const metricIds = (document) =>
    Object.keys(document.structure.nodes)
      .filter((id) => id.startsWith("reorder--metric-"))
      .sort();
  assert.deepEqual(metricIds(before), metricIds(after));
  assert.throws(
    () =>
      makeDocument([
        ...metrics,
        { id: "delta", value: "4", label: "delta" },
        { id: "epsilon", value: "5", label: "epsilon" },
      ]),
    /Expected at most 4 items/u,
  );
});

test("authored absolute geometry on a metric card survives target composition", () => {
  const card = studioStarterDeckSpec.structure.nodes["studio-metrics--metric-revenue"];
  const source = applyDeckPatch(studioStarterDeckSpec, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "place-metric-card",
    baseRevision: studioStarterDeckSpec.provenance.revision,
    operations: [
      {
        type: "set-props",
        targetId: card.id,
        props: {
          style: {
            ...card.props.style,
            position: "absolute",
            left: 72,
            top: 160,
            width: 210,
            height: 180,
            flexGrow: 0,
            flexShrink: 0,
            allowOverlap: true,
            allowOutside: true,
          },
        },
      },
    ],
  }).document;
  for (const target of targets) {
    const compiled = composeDocumentForTarget(source, target).compiledDocument;
    assert.deepEqual(compiled.structure.nodes["studio-metrics--metric-revenue"].props.style.position, "absolute");
    assert.equal(compiled.structure.nodes["studio-metrics--metric-revenue"].props.style.left, 72);
    assert.equal(compiled.structure.nodes["studio-metrics--metric-revenue"].props.style.top, 160);
    assert.equal(compiled.structure.nodes["studio-metrics--metric-revenue"].props.style.width, 210);
    assert.equal(compiled.structure.nodes["studio-metrics--metric-revenue"].props.style.height, 180);
  }
});

test("an unregistered versioned pattern returns an explicit diagnostic and no derived mutation", () => {
  const source = toDeckSpec(
    Deck({
      id: "unknown-deck",
      layout: "wide",
      children: Slide({
        id: "unknown-slide",
        children: Box({
          id: "unknown-layout--layout-wide",
          role: "pptx-ui.pattern/unknown@1",
          children: Text({ id: "unknown-text", children: "Keep me" }),
        }),
      }),
    }),
    { source: "unknown-pattern-test" },
  );
  const result = composeDocumentForTarget(source, "portrait");
  assert.equal(result.compiledDocument, source);
  assert.equal(result.targetPatch.baseRevision, source.provenance.revision);
  assert.equal(result.targetPatch.operations.length, 0);
  assert.deepEqual(
    result.diagnostics.map((diagnostic) => diagnostic.code),
    ["UNSUPPORTED_TARGET_PATTERN"],
  );
});
