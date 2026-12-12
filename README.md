<p align="center">
  <img src="docs/images/brand/og.png" alt="PPTX UI: write slides in React, get PowerPoint files people can edit" width="100%">
</p>

<p align="center">
  <a href="docs/CONCEPTS.md">Concepts</a> ·
  <a href="docs/GETTING_STARTED.md">Get started</a> ·
  <a href="#templates">Templates</a> ·
  <a href="examples/gallery">Gallery</a> ·
  <a href="docs/COMPONENTS.md">Components</a> ·
  <a href="packages/mcp/README.md">Agents</a>
</p>

<br>

## Start a deck

From the checkout, use Node 24.15+ (24.x) or 26+ and pnpm 12.25.1.

```sh
pnpm bootstrap:local
pnpm build
pnpm exec pptx-ui init examples/my-deck --template swiss
cd examples/my-deck
pnpm install
pnpm run dev
```

Edit `deck.tsx` and save to refresh the preview. Run `pnpm run check` to catch typing and layout problems, then `pnpm run build` to write `dist/deck.pptx`. Browse designs with `pnpm exec pptx-ui init --list` or omit `--template` for a two-slide starter.

## Explore the library

With the CLI installed, run `pptx-ui guide components` to browse the [component library](docs/COMPONENTS.md) or `pptx-ui add --list` to find a full template.

```sh
pptx-ui guide components Kpi > metric.tsx
pptx-ui build metric.tsx --out dist
```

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

## What's stable

PPTX UI is in alpha. Starting with `0.1`, the stable APIs follow semver.

| Stable                                                                                    | Experimental                                                  |
| ----------------------------------------------------------------------------------------- | ------------------------------------------------------------- |
| `pptx-ui`: primitives, components, themes, `toPptx`, `toHtml`, `render`, `toPptxResponse` | Studio (`pnpm studio`), the visual editor and TSX write-back  |
| `<Tailwind>` and its [utility reference](docs/TAILWIND_REFERENCE.md)                      | The foreign-template bridge and source registry hosting       |
| Lint diagnostics and the layout snapshot format                                           | `pptx-ui/layout`, `pptx-ui/text` and the renderer subpaths    |
| `pptx-ui build`, `lint`, `preview` and the MCP edit loop                                  | `pptx-ui/shadcn` theme import and `pptx-ui/components/themes` |

Every subpath's tier is recorded in [`api/stability.json`](api/stability.json) and checked in CI. What each viewer does with the output is in [Compatibility](docs/COMPATIBILITY.md); PowerPoint results stay marked unverified until an Office runner has recorded them.

## Run the examples

Using the packages needs Node 22.15 or later. Working on this repository needs Node 24.15+ and pnpm 12.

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

## Templates

[![Ten PowerPoint covers with editable illustrations, charts and typography](docs/images/readme/templates.png)](website/public/gallery/templates.zip)

[Download the collection](website/public/gallery/templates.zip) · [Browse the templates and components](docs/TEMPLATES.md)

The collection includes ten PowerPoint decks, 53 slides and 26 reusable React components. The ZIP contains the editable presentations, their TSX source and a starter project. To copy one template into an existing PPTX UI project, use its registry name.

```sh
npx pptx-ui add swiss-template
npx pptx-ui preview templates/swiss.tsx
```

Run `pnpm visual:templates` in this repository with LibreOffice and Poppler installed to render every deck and review the contact sheets in `artifacts/templates/`.

## Gallery

[![The editable slide, a cover with eleven overlapping circles in iris, coral and gold](tests/visual-baselines/research-deck/hero.png)](website/public/gallery/showcase/showcase.pptx)

**The editable slide** is an eight-slide field guide. Try changing the fill of a circle on the cover or editing the chart data on slide seven.

[Download the PowerPoint](website/public/gallery/showcase/showcase.pptx) · [Get the starter ZIP](website/public/gallery/showcase/starter.zip) · [Read the React source](examples/research-deck/src/deck.tsx)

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

| Guide                                               | What it covers                                  |
| --------------------------------------------------- | ----------------------------------------------- |
| [Concepts in five minutes](docs/CONCEPTS.md)        | The pipeline, IDs, themes, diagnostics, patches |
| [Getting started](docs/GETTING_STARTED.md)          | Install, write a slide, build and preview       |
| [Theming](packages/pptx-ui/docs/theming.md)         | Bring your shadcn/ui palette, or write a theme  |
| [The `pptx-ui` package](packages/pptx-ui/README.md) | `toPptx` in a server route or the browser       |
| [Agents](packages/mcp/README.md)                    | The MCP server and its edit loop                |
| [Compatibility](docs/COMPATIBILITY.md)              | What survives export, viewer by viewer          |

## License

[MIT](LICENSE)

<br>

<p align="center">
  <img src="docs/images/readme/banner.png" alt="A wall of slides made with PPTX UI: tables, charts, flowcharts, quotes and title slides" width="100%">
</p>
