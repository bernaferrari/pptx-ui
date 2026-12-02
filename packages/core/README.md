# @pptx-ui/core

Build an editable deck from plain data. Core has zero runtime dependencies. Applications using Vue, Solid or another framework can supply a snapshot of their data to this function.

```js
import { createDeckSpec } from "@pptx-ui/core";

function resultsDeck(total) {
  return createDeckSpec({
    type: "deck",
    props: { id: "week" },
    children: [
      {
        type: "slide",
        props: { id: "results" },
        children: [
          {
            type: "text",
            props: { id: "visitors", role: "title" },
            children: [`${total} visitors this week`],
          },
        ],
      },
    ],
  });
}

const document = resultsDeck(240);
```

In a Node.js 24+ script, pass the document to the exporter. The same function works with typed slide constructors.

```js
import { writeFile } from "node:fs/promises";
import { renderToPptx } from "@pptx-ui/export";

const { bytes } = await renderToPptx(document);
await writeFile("results.pptx", bytes);
```

For a download route and bindings for React, Vue, Angular and Solid, see the [app integration guide](../export/README.md). Use `@pptx-ui/jsx` for typed semantic JSX or `@pptx-ui/node` for React components and hooks. Each produces the same revisioned document and accepts the same semantic edits.
