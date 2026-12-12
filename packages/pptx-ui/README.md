# PPTX UI

**Write slides in React. Edit them in PowerPoint.**

Build a presentation from your app’s data. Text, tables, and charts stay editable in the exported `.pptx`.

```tsx
import { Deck, Slide, Kpi, toPptx, toHtml } from "pptx-ui";

const deck = (
  <Deck id="report">
    <Slide id="growth" title="Subscriber growth">
      <Kpi id="readers" label="Monthly readers" value="12,400" delta={18} />
    </Slide>
  </Deck>
);

const bytes = await toPptx(deck);
const preview = await toHtml(deck);
```

Use `toPptxResponse(deck, { filename: "report.pptx" })` to return the file from a server route. To write it to disk in Node, use `renderPresentation` from `pptx-ui/node`.

[Templates](https://github.com/bernaferrari/pptx-ui/blob/main/docs/TEMPLATES.md) · [Components](https://github.com/bernaferrari/pptx-ui/blob/main/docs/COMPONENTS.md) · [CLI](https://github.com/bernaferrari/pptx-ui/tree/main/packages/cli) · [AI agents](https://github.com/bernaferrari/pptx-ui/tree/main/packages/mcp)
