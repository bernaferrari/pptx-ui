# @pptx-ui/node

React-first authoring and one-call compilation for Node.js.

For deck authoring, target discovery and patch examples, read the [installed agent guide](docs/llms.txt) or run `pptx-ui guide`.

```tsx
import { Deck, MetricCard, Slide, Text, renderPresentation } from "@pptx-ui/node";

const deck = (
  <Deck id="review" layout="wide">
    <Slide id="summary">
      <Text id="title" role="title">Quarterly review</Text>
      <MetricCard id="growth" value="42%" label="growth" />
    </Slide>
  </Deck>
);

const result = await renderPresentation(deck, {
  outputPath: "review.pptx",
  layout: "yoga",
  text: "skia",
  strict: true,
});
```

For an HTTP response or an attachment, call `renderToPptx(deck)` from the same import. It returns `{ bytes, mediaType, diagnostics, convertedAssets }` and rejects on compilation errors by default. A plain JavaScript template can use the same function from `@pptx-ui/export` without installing React.

Sidecars are written next to the PPTX unless you disable them:

- `review.html` — designed preview (frames stay toggleable)
- `review.manifest.json`
- `review.diagnostics.json`
- `review.layout.json`

The main entry point re-exports the real React primitives, first-party component
patterns, React evaluator, compiler and patch APIs. The zero-dependency semantic
JSX primitives remain available from `@pptx-ui/node/jsx`.

## PPTX UI-owned source recovery

Plain library rendering remains compatible and does not embed source unless the
caller opts in with `embeddedSource`. Studio exports enable it automatically.

```ts
import { readFile } from "node:fs/promises";
import { readOwnedPptx } from "@pptx-ui/node";

const recovered = await readOwnedPptx(await readFile("review.pptx"));

if (recovered.status === "owned") {
  console.log(recovered.document, recovered.metadata.revision);
} else if (recovered.status === "no-source") {
  console.log("Foreign or legacy PPTX; semantic import is unsupported.");
} else {
  console.error(recovered.code, recovered.message);
}
```

This API promises lossless recovery only for a valid PPTX UI-owned source part.
It does not reconstruct DeckSpec from arbitrary PowerPoint objects. Integrity is
a corruption check, not an authorship signature.

## Foreign PPTX template bridge

The optional bridge inspects template metadata and binds canonical DeckSpec
content into a selected foreign layout without claiming arbitrary import:

```ts
import { readFile, writeFile } from "node:fs/promises";
import {
  createTemplateBinding,
  exportTemplateCopy,
  inspectForeignPptxTemplate,
} from "@pptx-ui/node";

const original = await readFile("corporate-template.pptx");
const inspected = await inspectForeignPptxTemplate(original);

if (inspected.status === "ok") {
  const layout = inspected.spec.layouts.find((item) => item.support === "supported")!;
  const title = inspected.spec.placeholders.find(
    (item) => item.layoutId === layout.id && item.acceptedContentKinds.includes("text"),
  )!;
  const binding = createTemplateBinding(inspected.spec, document, layout.id, [
    { nodeId: "report-title", placeholderId: title.id, operation: "set-text" },
  ]);
  const exported = await exportTemplateCopy(original, inspected.spec, binding, document);
  if (exported.status === "ok") {
    await writeFile("report-from-template.pptx", exported.bytes);
    console.log(exported.report.untouched.length, "parts preserved byte-for-byte");
  }
}
```

The adapter exact-pins `@office-kit/pptx` 0.30.0 and requires Node >=22.18.
It is optional so Node 22.0–22.17 retain the compiler and renderer without the
template bridge. Encrypted, macro-enabled, malformed, unsafe, oversized, stale, or
incompatible inputs return named refusals. The API never overwrites the source
bytes and never exposes raw XML or adapter objects.
