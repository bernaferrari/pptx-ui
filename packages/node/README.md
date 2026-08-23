# @pptx-ui/node

One-call compile and render for Node.js.

```ts
import { renderPresentation } from "@pptx-ui/node";
import { deck } from "./deck.js";

const result = await renderPresentation(deck, {
  outputPath: "review.pptx",
  layout: "yoga",
  text: "skia",
  strict: true,
});
```

Sidecars are written next to the PPTX unless you disable them:

- `review.html` — designed preview (frames stay toggleable)
- `review.manifest.json`
- `review.diagnostics.json`
- `review.layout.json`

Also re-exports `Deck`, `Slide`, `Text`, `Table`, `Chart`, `compile`, `applyDeckPatch` and `toDeckSpec`.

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

The adapter exact-pins `@office-kit/pptx` 0.12.0 and requires Node >=22.18.
It is optional so the package's existing Node >=20 compiler/renderer contract is
unchanged. Encrypted, macro-enabled, malformed, unsafe, oversized, stale, or
incompatible inputs return named refusals. The API never overwrites the source
bytes and never exposes raw XML or adapter objects.
