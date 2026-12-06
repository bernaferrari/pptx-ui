<p align="center">
  <img src="docs/images/brand/og.png" alt="PPTX UI: write slides in React, get PowerPoint files people can edit" width="100%">
</p>

<p align="center">
  <a href="docs/GETTING_STARTED.md">Get started</a> ·
  <a href="examples/gallery">Gallery</a> ·
  <a href="docs/COMPONENTS.md">Components</a> ·
  <a href="packages/mcp/README.md">Agents</a>
</p>

<br>

## Install

PPTX UI is available from this checkout during the alpha. Follow the
[local package installation guide](docs/GETTING_STARTED.md#add-slides-to-an-existing-react-app)
to add it to an existing app. After installation, run `npx pptx-ui add zinc-theme`
to copy the theme into your project.

## Example

```tsx
import { Deck, Slide, Table, Text } from "pptx-ui";
import { zincTheme } from "./themes/zinc.ts";

export default (
  <Deck theme={zincTheme}>
    <Slide style={{ justifyContent: "center" }}>
      <Text role="title">Every mix grew better under cover.</Text>
      <Table
        header
        columns={[{ header: "Seed mix" }, { header: "Open bench" }, { header: "Covered" }]}
        rows={[
          ["Meadow", "57", "74"],
          ["Upland", "52", "68"],
          ["Coastal", "41", "63"],
        ]}
      />
    </Slide>
  </Deck>
);
```

```sh
npx pptx-ui build deck.tsx --out dist
```

<p align="center">
  <img src="docs/images/readme/example.png" alt="The exported slide: the title above a three-column table with right-aligned numbers" width="720">
</p>

`dist/deck.pptx` holds a real title and a real table. Open it in PowerPoint, click into a cell and type. Nothing is a screenshot.

## In your app

The same deck becomes a file anywhere: a server route, a script or a button in the browser.

```ts
import { render, toPptx, toPptxResponse } from "pptx-ui";

const bytes = await render(deck); // editable .pptx bytes (same as toPptx(deck))
const html = await render(deck, { html: true }); // standalone HTML preview

// Or return directly from a Next.js, Hono, Remix, Bun, Deno, or Cloudflare route:
export const GET = () => toPptxResponse(deck, { filename: "review.pptx" });
```

## Why PPTX UI

- **Native, not pictures.** Text, tables, charts, shapes and connectors export as PowerPoint objects. The deck stays editable after you hand it off.
- **Components you own.** Like [shadcn/ui](https://ui.shadcn.com), themes and components are source files you copy into your project and change. Run `pptx-ui add zinc-theme` and the file is yours.
- **Checked before export.** Text that overflows, shapes that overlap, low contrast and text below its minimum size come back as diagnostics, not surprises in the meeting.
- **Safe for agents.** `pptx-ui mcp` gives an agent typed edits with revision checks and undo, and renders each slide so it can see its own work.

## Run the examples

You need Node 24.15 or later and pnpm 12.

```sh
git clone https://github.com/bernaferrari/pptx-ui.git && cd pptx-ui
pnpm install && pnpm build
pnpm exec pptx-ui preview examples/readme.tsx
```

Edit `examples/readme.tsx` and the preview reloads. To add slides to an app you already have, follow the [getting started guide](docs/GETTING_STARTED.md#add-slides-to-an-existing-react-app).

### Try the quarterly review

Run `pnpm website:dev` and open **Try the quarterly review**. Swap in a customer, a logo and a sales CSV, step through the discussion, then download:

- **the portable deck**, which reveals each point on its own editable slide in PowerPoint and Google Slides;
- **the PowerPoint animation deck**, which keeps each discussion on one slide with native Appear effects;
- **the TSX source**, or **a starter ZIP**: unzip it, then `npm install && npm run build`.

## Gallery

<table>
  <tr>
    <td width="50%" valign="top"><img src="docs/images/readme/data-deck-table.png" alt="Three stat cards above a five-row table"><br><sub><code>Card</code> · <code>Badge</code> · <code>Table</code></sub></td>
    <td width="50%" valign="top"><img src="docs/images/readme/timeline-deck-pipeline.png" alt="A flowchart with a decision and a dashed branch"><br><sub><code>Flowchart</code> · <code>Connector</code></sub></td>
  </tr>
  <tr>
    <td width="50%" valign="top"><img src="docs/images/readme/data-deck-charts.png" alt="An area chart and a stacked bar chart in two cards"><br><sub><code>Chart</code> · area and stacked bar</sub></td>
    <td width="50%" valign="top"><img src="docs/images/readme/metrics-deck-quarterly.png" alt="Four metric cards with large values"><br><sub><code>MetricGridSlide</code> · <code>MetricCard</code></sub></td>
  </tr>
  <tr>
    <td width="50%" valign="top"><img src="docs/images/readme/quote-deck-pull-two.png" alt="Three quote cards with attributions"><br><sub><code>Card</code> · <code>Badge</code> · <code>Separator</code></sub></td>
    <td width="50%" valign="top"><img src="docs/images/readme/title-deck-divider.png" alt="A dark section divider with a large number and three numbered items"><br><sub>Section divider · <code>midnight-theme</code></sub></td>
  </tr>
</table>

Each deck in [`examples/gallery`](examples/gallery) has its source and a `.pptx` to download. See [every component](docs/COMPONENTS.md).

## Docs

| Guide                                               | What it covers                                 |
| --------------------------------------------------- | ---------------------------------------------- |
| [Getting started](docs/GETTING_STARTED.md)          | Install, write a slide, build and preview      |
| [Theming](packages/pptx-ui/docs/theming.md)         | Bring your shadcn/ui palette, or write a theme |
| [The `pptx-ui` package](packages/pptx-ui/README.md) | `toPptx` in a server route or the browser      |
| [Agents](packages/mcp/README.md)                    | The MCP server and its edit loop               |
| [Compatibility](docs/COMPATIBILITY.md)              | What survives export, viewer by viewer         |

## License

[MIT](LICENSE)

<br>

<p align="center">
  <img src="docs/images/readme/banner.png" alt="A wall of slides made with PPTX UI: tables, charts, flowcharts, quotes and title slides" width="100%">
</p>
