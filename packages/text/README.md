# @pptx-ui/text

Measure text and resolve line breaks before export. Use `new SkiaTextMeasurer()` for real font measurement and `new HeuristicTextMeasurer()` for fast structural fixtures. A build machine needs the fonts used by its decks.

```js
import { SkiaTextMeasurer } from "@pptx-ui/text";
import { renderToPptx } from "@pptx-ui/export";

const text = new SkiaTextMeasurer({ fontAliases: { BrandSans: "Liberation Sans" } });
const { bytes, diagnostics } = await renderToPptx(deck, { text });
```

An alias controls measurement. The exported PowerPoint retains the authored family name. Check font and overflow diagnostics when changing fonts. [Style slide text](../pptx-ui/docs/typography.md).
