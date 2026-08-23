# Optional Studio metrics

Studio metrics are disabled by default. The alpha has no analytics vendor and no
network sink. `@pptx-ui/core` exposes a narrow `StudioMetricsSink` so a host may
explicitly opt into content-free product measurement or use the memory sink for
local debugging and tests.

The runtime validator accepts only:

- schema version;
- event name (`first-patch`, `compile`, `pptx-export`, `source-reopen`);
- product version;
- stage and success/failure/cancelled outcome;
- target and pattern ID when relevant;
- non-negative duration;
- counts grouped by compiler diagnostic code.

It rejects unknown keys and therefore cannot accept slide text, speaker notes,
images, filenames, filesystem paths, document/draft/revision/actor IDs, source
locations, asset URLs, serialized errors, DeckSpec, or an arbitrary payload.

```ts
import {
  createMemoryStudioMetricsSink,
  createStudioMetricsRecorder,
} from "@pptx-ui/core";

const sink = createMemoryStudioMetricsSink(); // explicit local opt-in
const record = createStudioMetricsRecorder(sink);

await record({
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
```

The alpha activation funnel is first semantic patch → clean compile → native
PPTX export → source reopen. Measuring it never justifies collecting the source
itself. `tests/studio-metrics.test.mjs` fails if a forbidden key or arbitrary
nested payload enters the schema.
