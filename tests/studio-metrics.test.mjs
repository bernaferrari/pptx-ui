import test from "node:test";
import assert from "node:assert/strict";
import {
  createMemoryStudioMetricsSink,
  createStudioMetricsRecorder,
  disabledStudioMetricsSink,
  isStudioMetricEvent,
} from "pptx-ui/studio-protocol";

const cleanCompile = Object.freeze({
  schemaVersion: 1,
  name: "compile",
  productVersion: "0.0.0-alpha.3",
  stage: "compile",
  outcome: "success",
  target: "wide",
  patternId: "metric-grid",
  durationMs: 148,
  diagnosticCodeCounts: { "layout/overflow": 0 },
});

test("Studio metrics are disabled by default and accept only the content-free schema", async () => {
  assert.equal(isStudioMetricEvent(cleanCompile), true);
  const recorder = createStudioMetricsRecorder(disabledStudioMetricsSink);
  await recorder(cleanCompile);

  for (const forbidden of [
    { content: "secret slide" },
    { filename: "board.pptx" },
    { path: "/Users/example/private.tsx" },
    { documentId: "deck-123" },
    { revision: "fnv1a64:secret" },
    { sourceLocation: { file: "deck.tsx", line: 1 } },
    { error: new Error("contains source") },
    { assetUrl: "https://example.test/private.png" },
  ]) {
    assert.equal(isStudioMetricEvent({ ...cleanCompile, ...forbidden }), false);
  }
});

test("explicit memory sink records an immutable allowlisted event", async () => {
  const sink = createMemoryStudioMetricsSink();
  await createStudioMetricsRecorder(sink)(cleanCompile);
  assert.equal(sink.events.length, 1);
  assert.deepEqual(sink.events[0], cleanCompile);
  assert.equal(Object.isFrozen(sink.events[0]), true);
  assert.equal(Object.isFrozen(sink.events[0].diagnosticCodeCounts), true);
});

test("recorder rejects runtime objects that bypass TypeScript", async () => {
  const sink = createMemoryStudioMetricsSink();
  await assert.rejects(
    createStudioMetricsRecorder(sink)({ ...cleanCompile, arbitrary: { document: "no" } }),
    /non-allowlisted/u,
  );
  assert.equal(sink.events.length, 0);
});
