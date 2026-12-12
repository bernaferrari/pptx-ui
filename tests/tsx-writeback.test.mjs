import test from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, readFile, readdir, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DECK_PATCH_SCHEMA_VERSION, serializeRawElement, toDeckSpec, token } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { analyzeTsxWriteback, applyTsxTextEdits, TsxWritebackService } from "@pptx-ui/mcp/tsx-writeback";
import { MetricCard, MetricGridSlide } from "pptx-ui/components";
import { metricGridSourceEditAdapter } from "pptx-ui/studio-protocol";

const relativeFile = "src/deck.tsx";
const source = `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
export const deck = <Deck id="write-deck"><Slide id="write-slide" hidden={false}><Text id="write-title">Original</Text></Slide></Deck>;
`;
const hash = createHash("sha256").update(source).digest("hex");
const document = toDeckSpec(
  Deck({
    id: "write-deck",
    children: Slide({ id: "write-slide", hidden: false, children: Text({ id: "write-title", children: "Original" }) }),
  }),
);

function map(entries = {}) {
  const authored = (line, column = 1) => ({
    file: relativeFile,
    startLine: line,
    startColumn: column,
    kind: "primitive",
    fileHash: hash,
  });
  return {
    schemaVersion: 1,
    format: "pptx-ui-source-map/v1",
    deckRevision: document.provenance.revision,
    sources: {
      "write-deck": { authored: authored(3) },
      "write-slide": { authored: authored(3) },
      "write-title": { authored: authored(3) },
      ...entries,
    },
  };
}

function patch(operations) {
  return {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "writeback-test",
    baseRevision: document.provenance.revision,
    operations,
  };
}

test("analyzer returns exact literal text and prop edits without executing source", () => {
  const sourceText = source.replace("export const", "/* 🎞 */ export const");
  const sourceMap = map();
  for (const entry of Object.values(sourceMap.sources)) {
    entry.authored.fileHash = createHash("sha256").update(sourceText).digest("hex");
  }
  const analysis = analyzeTsxWriteback({
    relativeFile,
    sourceText,
    sourceMap,
    document,
    patch: patch([
      { type: "set-text", targetId: "write-title", text: "Changed {safely}" },
      { type: "set-props", targetId: "write-slide", props: { hidden: true } },
    ]),
  });
  assert.equal(analysis.supported, true);
  assert.equal(analysis.edits.length, 2);
  const next = applyTsxTextEdits(sourceText, analysis.edits);
  assert.match(next, /hidden=\{true\}/u);
  assert.match(next, /\{"Changed \{safely\}"\}/u);
  assert.equal(sourceText.includes("Changed"), false);
});

test("write-back rejects malformed TSX before proposing literal edits", () => {
  const sourceText = source.replace("</Text>", "</Image>");
  const analysis = analyzeTsxWriteback({
    relativeFile,
    sourceText,
    sourceMap: map(),
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Changed" }]),
  });
  assert.equal(analysis.reason, "PARSE_ERROR");
  assert.match(analysis.explanation, /closing tag/u);
});

test("analyzer names non-literal, dynamic-id, component-boundary, stale and mismatch refusals", () => {
  const expressionSource = source.replace("Original", "{title}");
  const expressionHash = createHash("sha256").update(expressionSource).digest("hex");
  const expressionMap = map();
  for (const entry of Object.values(expressionMap.sources)) entry.authored.fileHash = expressionHash;
  const nonLiteral = analyzeTsxWriteback({
    relativeFile,
    sourceText: expressionSource,
    sourceMap: expressionMap,
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Changed" }]),
  });
  assert.equal(nonLiteral.reason, "NON_LITERAL");

  const dynamicSource = source.replace('id="write-title"', "id={titleId}");
  const dynamicHash = createHash("sha256").update(dynamicSource).digest("hex");
  const dynamicMap = map();
  for (const entry of Object.values(dynamicMap.sources)) entry.authored.fileHash = dynamicHash;
  dynamicMap.sources["write-title"].authored.startColumn = dynamicSource.split("\n")[2].indexOf("<Text") + 1;
  const dynamic = analyzeTsxWriteback({
    relativeFile,
    sourceText: dynamicSource,
    sourceMap: dynamicMap,
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Changed" }]),
  });
  assert.equal(dynamic.reason, "DYNAMIC_ID");

  const boundaryMap = map({
    "write-title": {
      authored: { file: relativeFile, startLine: 3, startColumn: 1, kind: "primitive", fileHash: hash },
      invocation: {
        file: relativeFile,
        startLine: 3,
        startColumn: 1,
        kind: "component-invocation",
        fileHash: hash,
        component: "TitleCard",
      },
    },
  });
  const boundary = analyzeTsxWriteback({
    relativeFile,
    sourceText: source,
    sourceMap: boundaryMap,
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Changed" }]),
  });
  assert.equal(boundary.reason, "COMPONENT_BOUNDARY");

  const stale = analyzeTsxWriteback({
    relativeFile,
    sourceText: `${source}\n`,
    sourceMap: map(),
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Changed" }]),
  });
  assert.equal(stale.reason, "STALE_SOURCE");

  const mismatchDocument = JSON.parse(JSON.stringify(document));
  mismatchDocument.data["write-title"] = "Different";
  const mismatchMap = map();
  mismatchMap.deckRevision = mismatchDocument.provenance.revision;
  const mismatch = analyzeTsxWriteback({
    relativeFile,
    sourceText: source,
    sourceMap: mismatchMap,
    document: mismatchDocument,
    patch: { ...patch([{ type: "set-text", targetId: "write-title", text: "Changed" }]), baseRevision: undefined },
  });
  assert.equal(mismatch.reason, "VALUE_MISMATCH");
});

test("MetricGrid adapter owns literal invocation text, tone, add, remove and reorder edits", () => {
  const metricSource = `/** @jsxImportSource @pptx-ui/core */
import { Deck } from "@pptx-ui/core/jsx";
import { MetricGridSlide } from "pptx-ui/components";
export const deck = <Deck id="metric-deck"><MetricGridSlide id="metrics" eyebrow="BOARD" title="Metrics" metrics={[{ id: "a", value: "1", label: "Alpha" }, { id: "b", value: "2", label: "Beta", tone: "accent" }]} /></Deck>;
`;
  const metricHash = createHash("sha256").update(metricSource).digest("hex");
  const metricDocument = toDeckSpec(
    Deck({
      id: "metric-deck",
      children: MetricGridSlide({
        id: "metrics",
        eyebrow: "BOARD",
        title: "Metrics",
        metrics: [
          { id: "a", value: "1", label: "Alpha" },
          { id: "b", value: "2", label: "Beta", tone: "accent" },
        ],
      }),
    }),
  );
  const invocation = {
    file: "src/metrics.tsx",
    startLine: 4,
    startColumn: 38,
    kind: "component-invocation",
    fileHash: metricHash,
    component: "MetricGridSlide",
  };
  const ids = [
    "metrics--header--title",
    "metrics--metric-a",
    "metrics--metric-a--value",
    "metrics--metric-b--accent",
    "metrics--metrics--layout-wide",
  ];
  const metricMap = {
    schemaVersion: 1,
    format: "pptx-ui-source-map/v1",
    deckRevision: metricDocument.provenance.revision,
    sources: Object.fromEntries(ids.map((id) => [id, { invocation }])),
  };
  const reorderedA = serializeRawElement(MetricCard({ id: "metrics--metric-a", value: "10", label: "Alpha" }));
  const insertedC = serializeRawElement(
    MetricCard({ id: "metrics--metric-c", value: "3", label: "Gamma", tone: "warning" }),
  );
  const metricPatch = {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "metric-adapter",
    baseRevision: metricDocument.provenance.revision,
    operations: [
      { type: "set-text", targetId: "metrics--header--title", text: "Updated metrics" },
      { type: "set-text", targetId: "metrics--metric-a--value", text: "10" },
      { type: "set-props", targetId: "metrics--metric-b--accent", props: { fill: token("colors.warning") } },
      { type: "remove-node", targetId: "metrics--metric-a" },
      { type: "insert-child", parentId: "metrics--metrics--layout-wide", index: 1, node: reorderedA },
      { type: "insert-child", parentId: "metrics--metrics--layout-wide", index: 2, node: insertedC },
    ],
  };
  const analysis = analyzeTsxWriteback({
    relativeFile: "src/metrics.tsx",
    sourceText: metricSource,
    sourceMap: metricMap,
    document: metricDocument,
    patch: metricPatch,
    patternAdapters: [metricGridSourceEditAdapter],
  });
  assert.equal(analysis.supported, true, analysis.explanation);
  const next = applyTsxTextEdits(metricSource, analysis.edits);
  assert.match(next, /title=\{"Updated metrics"\}/u);
  assert.match(next, /id: "b", value: "2", label: "Beta", tone: "warning"/u);
  assert.match(next, /id: "a", value: "10", label: "Alpha", tone: "primary"/u);
  assert.match(next, /id: "c", value: "3", label: "Gamma", tone: "warning"/u);
  assert.ok(next.indexOf('id: "b"') < next.indexOf('id: "a"'));

  const computed = metricSource.replace("metrics={[", "metrics={items ?? [");
  const computedHash = createHash("sha256").update(computed).digest("hex");
  const computedMap = structuredClone(metricMap);
  for (const entry of Object.values(computedMap.sources)) entry.invocation.fileHash = computedHash;
  const refused = analyzeTsxWriteback({
    relativeFile: "src/metrics.tsx",
    sourceText: computed,
    sourceMap: computedMap,
    document: metricDocument,
    patch: metricPatch,
    patternAdapters: [metricGridSourceEditAdapter],
  });
  assert.equal(refused.reason, "NON_LITERAL");
});

test("MetricGrid adapter still maps starter wide reorder and also derives invocation from metric node parents", () => {
  const metricSource = `/** @jsxImportSource @pptx-ui/core */
import { Deck } from "@pptx-ui/core/jsx";
import { MetricGridSlide } from "pptx-ui/components";
export const deck = <Deck id="metric-deck"><MetricGridSlide id="metrics" eyebrow="BOARD" title="Metrics" metrics={[{ id: "a", value: "1", label: "Alpha" }, { id: "b", value: "2", label: "Beta" }]} /></Deck>;
`;
  const metricHash = createHash("sha256").update(metricSource).digest("hex");
  const metricDocument = toDeckSpec(
    Deck({
      id: "metric-deck",
      children: MetricGridSlide({
        id: "metrics",
        eyebrow: "BOARD",
        title: "Metrics",
        metrics: [
          { id: "a", value: "1", label: "Alpha" },
          { id: "b", value: "2", label: "Beta" },
        ],
      }),
    }),
  );
  const invocation = {
    file: "src/metrics.tsx",
    startLine: 4,
    startColumn: 38,
    kind: "component-invocation",
    fileHash: metricHash,
    component: "MetricGridSlide",
  };
  const metricMap = {
    schemaVersion: 1,
    format: "pptx-ui-source-map/v1",
    deckRevision: metricDocument.provenance.revision,
    sources: Object.fromEntries(
      ["metrics--metric-a", "metrics--metric-b", "metrics--metrics--layout-wide"].map((id) => [id, { invocation }]),
    ),
  };
  const reorderedA = serializeRawElement(MetricCard({ id: "metrics--metric-a", value: "1", label: "Alpha" }));

  function mapped(parentId) {
    return metricGridSourceEditAdapter.mapPatch(metricDocument, {
      schemaVersion: DECK_PATCH_SCHEMA_VERSION,
      id: `reorder-${parentId}`,
      baseRevision: metricDocument.provenance.revision,
      operations: [
        { type: "remove-node", targetId: "metrics--metric-a" },
        { type: "insert-child", parentId, index: 1, node: reorderedA },
      ],
    });
  }

  const starterWide = mapped("metrics--metrics--layout-wide");
  assert.equal(starterWide?.invocationId, "metrics");
  assert.equal(starterWide?.edits[1]?.kind, "array-item-insert");

  for (const parentId of [
    "metrics--metrics",
    "metrics--metrics--layout-portrait",
    "metrics--metrics-row-1--layout-portrait",
  ]) {
    const mappedParent = mapped(parentId);
    assert.equal(mappedParent?.invocationId, "metrics", parentId);
    assert.equal(mappedParent?.edits[1]?.kind, "array-item-insert", parentId);
  }

  const analysis = analyzeTsxWriteback({
    relativeFile: "src/metrics.tsx",
    sourceText: metricSource,
    sourceMap: metricMap,
    document: metricDocument,
    patch: {
      schemaVersion: DECK_PATCH_SCHEMA_VERSION,
      id: "starter-wide-regression",
      baseRevision: metricDocument.provenance.revision,
      operations: [
        { type: "remove-node", targetId: "metrics--metric-a" },
        { type: "insert-child", parentId: "metrics--metrics--layout-wide", index: 1, node: reorderedA },
      ],
    },
    patternAdapters: [metricGridSourceEditAdapter],
  });
  assert.equal(analysis.supported, true, analysis.explanation);
});

test("write-back validates staged changes and preserves edits made during validation", async (t) => {
  const projectRoot = await mkdtemp(join(tmpdir(), "pptx-ui-staged-writeback-"));
  t.after(() => rm(projectRoot, { recursive: true, force: true }));
  await mkdir(join(projectRoot, "src"));
  const sourceFile = join(projectRoot, relativeFile);
  const edited = source.replace("Original", "Saved in the editor");
  for (const validationFails of [true, false]) {
    await writeFile(sourceFile, source);
    const service = new TsxWritebackService({
      projectRoot,
      validate: async ({ file, sourceFile: authored, sourceText }) => {
        assert.equal(authored, sourceFile);
        assert.notEqual(file, sourceFile);
        assert.equal(await readFile(file, "utf8"), sourceText);
        assert.equal(await readFile(sourceFile, "utf8"), source);
        await writeFile(sourceFile, edited);
        if (validationFails) throw new Error("validation failed");
      },
    });
    const input = {
      relativeFile,
      sourceMap: map(),
      document,
      patch: patch([{ type: "set-text", targetId: "write-title", text: "Candidate" }]),
    };
    const preview = await service.preview(input);
    await assert.rejects(service.apply(preview.token, true), validationFails ? /validation failed/u : /STALE_SOURCE/u);
    assert.equal(await readFile(sourceFile, "utf8"), edited);
    assert.deepEqual(await readdir(join(projectRoot, "src")), ["deck.tsx"]);
  }
});

test("only one concurrent preview of the same base revision can commit", async (t) => {
  const projectRoot = await mkdtemp(join(tmpdir(), "pptx-ui-competing-writeback-"));
  t.after(() => rm(projectRoot, { recursive: true, force: true }));
  await mkdir(join(projectRoot, "src"));
  const file = join(projectRoot, relativeFile);
  await writeFile(file, source);
  let release;
  const barrier = new Promise((resolve) => {
    release = resolve;
  });
  let waiting = 0;
  const validate = async () => {
    if (++waiting === 2) release();
    await barrier;
  };
  const results = await Promise.allSettled(
    ["First", "Second"].map(async (text) => {
      const service = new TsxWritebackService({ projectRoot, validate });
      const preview = await service.preview({
        relativeFile,
        sourceMap: map(),
        document,
        patch: patch([{ type: "set-text", targetId: "write-title", text }]),
      });
      await service.apply(preview.token, true);
      return text;
    }),
  );
  const successes = results.filter((result) => result.status === "fulfilled");
  const failures = results.filter((result) => result.status === "rejected");
  assert.equal(successes.length, 1);
  assert.equal(failures.length, 1);
  assert.match(failures[0].reason.message, /STALE_SOURCE/u);
  assert.ok((await readFile(file, "utf8")).includes(JSON.stringify(successes[0].value)));
});

test("write-back service is diff-first, hash-bound, confined, atomic and rolls back validation failures", async () => {
  const projectRoot = await mkdtemp(join(tmpdir(), "pptx-ui-writeback-"));
  const sourceFile = join(projectRoot, relativeFile);
  await writeFile(sourceFile, source, { encoding: "utf8", recursive: false }).catch(async () => {
    const { mkdir } = await import("node:fs/promises");
    await mkdir(join(projectRoot, "src"));
    await writeFile(sourceFile, source, "utf8");
  });
  const service = new TsxWritebackService({ projectRoot });
  const preview = await service.preview({
    relativeFile,
    sourceMap: map(),
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Applied" }]),
  });
  assert.equal(preview.supported, true);
  assert.match(preview.diff, /^--- a\/src\/deck\.tsx/mu);
  assert.equal(await readFile(sourceFile, "utf8"), source);
  assert.deepEqual(await service.apply(preview.token, false), { applied: false, cancelled: true });
  assert.equal(await readFile(sourceFile, "utf8"), source);

  const second = await service.preview({
    relativeFile,
    sourceMap: map(),
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Applied" }]),
  });
  await service.apply(second.token, true);
  assert.match(await readFile(sourceFile, "utf8"), /\{"Applied"\}/u);

  await writeFile(sourceFile, source, "utf8");
  const rollbackService = new TsxWritebackService({
    projectRoot,
    validate: () => {
      throw new Error("validation failed");
    },
  });
  const rollbackPreview = await rollbackService.preview({
    relativeFile,
    sourceMap: map(),
    document,
    patch: patch([{ type: "set-text", targetId: "write-title", text: "Rollback" }]),
  });
  await assert.rejects(() => rollbackService.apply(rollbackPreview.token, true), /validation failed/u);
  assert.equal(await readFile(sourceFile, "utf8"), source);

  await assert.rejects(
    () => service.preview({ relativeFile: "../escape.tsx", sourceMap: map(), document, patch: patch([]) }),
    /project-relative/u,
  );
  const outside = join(projectRoot, "outside.tsx");
  await writeFile(outside, source, "utf8");
  const link = join(projectRoot, "src", "link.tsx");
  await symlink(outside, link);
  await assert.rejects(
    () => service.preview({ relativeFile: "src/link.tsx", sourceMap: map(), document, patch: patch([]) }),
    /symbolic links/u,
  );
});
