# @pptx-ui/render-pptx

Write a compiled layout to an editable Office presentation. Use this package when you already have the result of `compile`. Start with the [application export guide](../export/README.md) to render directly from a deck template.

```js
import { renderPptx, renderPptxBytes } from "@pptx-ui/render-pptx";

const output = await renderPptx(compiled.deck, { outputPath: "report.pptx" });
const { bytes, mediaType, convertedAssets } = await renderPptxBytes(compiled.deck);
```

File export also writes a manifest by default. Set `cwd` to the directory containing relative image assets. Inspect `convertedAssets` for media conversions performed under the deck's compatibility profile. [Viewer compatibility](../../docs/COMPATIBILITY.md).
