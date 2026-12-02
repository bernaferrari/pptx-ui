# @pptx-ui/render-image

Paint one compiled slide as a PNG. The image comes from the same layout the `.pptx` and HTML renderers use, so positions, text lines and colors match the export. Use it to look at a slide from a script, a test or an agent without opening PowerPoint.

```js
import { writeFile } from "node:fs/promises";
import { compilePresentation } from "@pptx-ui/node";
import { renderSlideImage } from "@pptx-ui/render-image";
import { deck } from "./deck.js";

const { deck: layout } = await compilePresentation(deck);
const image = await renderSlideImage(layout, "results", { scale: 2 });
await writeFile("results.png", image.bytes);
```

## Options

| Option       | Default         | Effect                                                                                               |
| ------------ | --------------- | ---------------------------------------------------------------------------------------------------- |
| `scale`      | `1.5`           | Pixels per point. A 960 × 540 pt slide becomes 1440 × 810 px. The image is capped at 4096 × 4096 px. |
| `cwd`        | `process.cwd()` | Folder that relative image paths resolve against. Images outside it aren't read.                     |
| `showFrames` | `false`         | Outline every frame and mark overflowing text in red, like the HTML preview's frame overlay.         |

## What it can't draw exactly

The result lists every node it approximated in `approximations`, with one of these reasons:

- `image-unavailable`: the image file is missing, unreadable or outside `cwd`. A grey crossed box is drawn in its frame.
- `chart-unrendered`: the chart couldn't be painted. Its frame is left empty.
- `unresolved-connector`: a connector's endpoints couldn't be found. Nothing is drawn.

Text is painted with Skia using the deck's fonts. PowerPoint, Keynote and Google Slides lay text out with their own engines, so line breaks can still differ in those apps.

The MCP server's `render_slide` tool uses this package.
