# @pptx-ui/render-html

Render a compiled layout as a standalone HTML preview. Preview and PowerPoint use the same measured frames and line breaks. The layout engine runs before this renderer.

```js
import { renderHtml, renderHtmlDocument } from "@pptx-ui/render-html";

const html = await renderHtmlDocument(compiled.deck);
await renderHtml(compiled.deck, { outputPath: "preview.html", diagnostics: compiled.diagnostics });
```

Use the string result for a local preview response. Use the file result for a build artifact. To start a preview that watches the deck source, see the [CLI guide](../cli/README.md).
