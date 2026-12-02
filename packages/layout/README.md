# @pptx-ui/layout

Resolve a semantic deck into frames measured in points. Yoga is the default engine for exports. The static engine supports a smaller flexbox implementation for predictable fixtures.

```js
import { compile } from "@pptx-ui/core";
import { YogaLayoutEngine } from "@pptx-ui/layout";
import { SkiaTextMeasurer } from "@pptx-ui/text";

const { deck, diagnostics } = compile(document, {
  layoutEngine: await YogaLayoutEngine.create(),
  textMeasurer: new SkiaTextMeasurer(),
  strict: true,
});
```

Pass the resulting `deck` to an HTML or PowerPoint renderer. Use `new StaticLayoutEngine()` when testing a layout with the static engine. For the complete export pipeline, see the [Node download guide](../export/README.md).
