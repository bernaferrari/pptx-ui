import assert from "node:assert/strict";
import test from "node:test";
import { applyDeckPatch, toDeckSpec } from "@pptx-ui/core";
import { Box, Chart, Deck, Slide, Text, Table } from "@pptx-ui/core/jsx";
import { compilePresentation } from "pptx-ui";
import { reviewDeck } from "pptx-ui/node";

const compile = (source) => compilePresentation(source, { layout: "static", text: "heuristic" });
const data = { kind: "bar", categories: ["April", "May"], series: [{ name: "Nests", values: [6, 12] }] };
function fixture() {
  return Deck({
    id: "field",
    children: [
      Slide({
        id: "obs",
        children: [
          Text({ id: "heading", role: "heading", children: "Field observations" }),
          Box({ id: "data", children: Chart({ id: "counts", ...data }) }),
        ],
      }),
      Slide({
        id: "details",
        children: [
          Text({ id: "details-title", role: "title", style: { fontSize: 18 }, children: "Details" }),
          Text({ id: "copy", role: "body", style: { fontSize: 20 }, children: "Habitat ".repeat(81) }),
        ],
      }),
    ],
  });
}

test("review measures visible copy, compares title and body, and keeps compiler severity", async () => {
  const source = fixture();
  const compiled = await compile(source);
  const report = reviewDeck(compiled, "review", { source });
  assert.equal(report.summary.slideCount, 2);
  assert.equal(report.summary.wordCount, 84);
  assert.equal(report.viewerVerification, "unverified");
  assert.equal(report.summary.errors, compiled.diagnostics.filter((d) => d.severity === "error").length);
  assert.ok(report.findings.some((f) => f.code === "design/dense-copy" && f.slideId === "details"));
  assert.ok(report.findings.some((f) => f.category === "hierarchy" && f.nodeId === "details-title"));
  assert.ok(report.findings.some((f) => f.category === "accessibility" && f.slideId === "obs"));
  assert.deepEqual(report.patches, []);
  const audit = reviewDeck(compiled, "audit", { source });
  assert.ok(audit.findings.every((f) => !f.code.startsWith("design/")));
  const suggestions = reviewDeck(compiled, "suggest", { slide: "details" }).suggestions;
  assert.ok(suggestions.length > 0 && suggestions.every((s) => s.action && s.slideId === "details"));
});

test("explain scopes descendants and reading order without embedding assets or data", async () => {
  const compiled = await compile(fixture());
  const result = reviewDeck(compiled, "explain", { node: "data" });
  assert.equal(result.summary.slideCount, 1);
  const [slide] = result.slides;
  assert.deepEqual(slide.readingOrder, ["counts"]);
  assert.equal(slide.editable.charts, 1);
  assert.deepEqual(
    slide.nodes.map((n) => n.id),
    ["data", "counts"],
  );
  assert.ok(slide.nodes[1].frame.width > 0);
  assert.doesNotMatch(JSON.stringify(result), /April|Habitat/);
  assert.throws(() => reviewDeck(compiled, "explain", { slide: "unknown" }), /Unknown slide/);
  assert.throws(() => reviewDeck(compiled, "explain", { slide: "details", node: "counts" }), /Unknown node/);
});

test("fix proposes reversible metadata only and checks stale sources and scope", async () => {
  const source = fixture();
  const before = toDeckSpec(source);
  const compiled = await compile(source);
  const result = reviewDeck(compiled, "fix", { source });
  assert.deepEqual(toDeckSpec(source), before);
  assert.equal(result.patches.length, 1);
  const [patch] = result.patches;
  assert.equal(patch.baseRevision, before.provenance.revision);
  assert.deepEqual(patch.operations, [
    { type: "set-props", targetId: "counts", props: { alt: "Nests — April 6, May 12." } },
    { type: "set-props", targetId: "obs", props: { title: "Field observations" } },
  ]);
  const applied = applyDeckPatch(before, patch);
  assert.equal(applyDeckPatch(applied.root, applied.inverse).revision, patch.baseRevision);
  const updated = await compile(applied.root);
  assert.deepEqual(
    updated.deck.slides[0].nodes.map((n) => n.frame),
    compiled.deck.slides[0].nodes.map((n) => n.frame),
  );
  assert.ok(!updated.diagnostics.some((d) => d.code === "a11y/missing-slide-title" || d.code === "a11y/chart-summary"));
  assert.deepEqual(reviewDeck(updated, "fix", { source: applied.root }).patches, []);
  assert.throws(() => reviewDeck(compiled, "fix", { source: applied.root }), /revision/);
  assert.throws(() => applyDeckPatch(applied.root, patch), /revision conflict/);
  assert.deepEqual(reviewDeck(compiled, "fix", { source, node: "counts" }).patches[0].operations, [
    patch.operations[0],
  ]);
  assert.deepEqual(reviewDeck(compiled, "fix").patches, []);
});

test("ambiguous headings, generated IDs and authored descriptions cannot trigger proposals", async () => {
  const source = Deck({
    id: "other",
    children: [
      Slide({
        id: "mixed",
        children: [
          Text({ id: "first", role: "heading", children: "North" }),
          Text({ id: "second", role: "heading", children: "South" }),
          Chart({ ...data }),
        ],
      }),
      Slide({
        children: [
          Text({ id: "another", role: "heading", children: "Findings" }),
          Chart({ id: "stats", alt: "Nests doubled.", ...data }),
        ],
      }),
    ],
  });
  const result = reviewDeck(await compile(source), "fix", { source });
  assert.deepEqual(result.patches, []);
  assert.ok(result.findings.some((f) => f.code === "editability/implicit-id"));
  assert.ok(result.findings.some((f) => f.code === "editability/implicit-slide-id"));
});

test("type scale, title consistency and visible table copy are measured", async () => {
  const source = Deck({
    id: "series",
    children: [32, 32, 32, 40].map((size, i) =>
      Slide({
        id: "page" + i,
        children: [
          Text({ id: "title" + i, role: "title", style: { fontSize: size }, children: "Sites" }),
          ...(i === 3
            ? [
                ...[14, 16, 18, 19, 20].map((fontSize) =>
                  Text({ id: "line" + fontSize, style: { fontSize }, children: "Item" }),
                ),
                Table({ id: "table", header: true, columns: [{ header: "Site name" }], rows: [["River bank"]] }),
              ]
            : []),
        ],
      }),
    ),
  });
  const report = reviewDeck(await compile(source), "review", { slide: "page3" });
  assert.ok(report.findings.some((f) => f.category === "consistency" && f.nodeId === "title3"));
  assert.ok(report.findings.some((f) => f.category === "typography" && f.code === "design/type-scale"));
  assert.equal(report.summary.wordCount, 10);
});
