<p align="center">
  <img src="docs/images/readme/banner.png" alt="A wall of slides made with PPTX UI: tables, charts, flowcharts, quotes and title slides" width="100%">
</p>

<h1 align="center">PPTX UI</h1>

<p align="center">Write slides in React. Get PowerPoint files people can edit.</p>

<p align="center">
  <a href="https://github.com/bernaferrari/pptx-ui/actions/workflows/verify.yml"><img alt="Verify" src="https://github.com/bernaferrari/pptx-ui/actions/workflows/verify.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="MIT license" src="https://img.shields.io/badge/license-MIT-blue.svg"></a>
</p>

<p align="center">
  <a href="docs/GETTING_STARTED.md">Get started</a> ·
  <a href="examples/gallery">Gallery</a> ·
  <a href="packages/components/README.md">Components</a> ·
  <a href="packages/mcp/README.md">Agents</a>
</p>

<br>

## Example

```tsx
import { Deck, Slide, Table, Text } from "@pptx-ui/node";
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
pptx-ui build deck.tsx --out dist
```

<p align="center">
  <img src="docs/images/readme/example.png" alt="The exported slide: the title above a three-column table with right-aligned numbers" width="720">
</p>

`dist/deck.pptx` holds a real title and a real table. Open it in PowerPoint, click into either and type. Nothing is a screenshot.

## Why

- **Native, not pictures.** Text, tables, charts, shapes and connectors export as PowerPoint objects, so the deck stays editable after you hand it off.
- **Components you own.** Like [shadcn/ui](https://ui.shadcn.com), themes and components are source files you copy in and change. `pptx-ui add zinc-theme` and the file is yours.
- **Checked before export.** Overflowing text, overlapping shapes, low contrast and text below its minimum size come back as diagnostics, not surprises in the meeting.
- **Agents can edit safely.** `pptx-ui mcp` gives an agent typed, revision-checked edits with undo, and renders the slide so it can look at its own work.

## Getting started

```sh
git clone https://github.com/bernaferrari/pptx-ui.git && cd pptx-ui
pnpm install && pnpm build
pnpm exec pptx-ui preview examples/readme.tsx
```

The preview reloads as you edit the file. Adding slides to an existing React app? Follow the [getting started guide](docs/GETTING_STARTED.md#add-slides-to-an-existing-react-app).

### Try the quarterly review

Run `pnpm website:dev` and open **Try the quarterly review** on the gallery page. Change the customer, logo and sales CSV, step through the discussion, then download the deck or its TSX. The portable `.pptx` steps through editable slides in PowerPoint and Google Slides. The PowerPoint animation download keeps each discussion on one slide with native Appear effects. The starter ZIP from the review is a standalone project: unzip it, then `npm install && npm run build` on Node 24.15 or later.

## Components

`Card` · `Badge` · `Table` · `Chart` · `Flowchart` · `Connector` · `Separator` · `MetricCard` · `HeroSlide` · [and more](packages/components/README.md)

<table>
  <tr>
    <td width="50%"><img src="docs/images/readme/data-deck-table.png" alt="Stat cards above a native table"></td>
    <td width="50%"><img src="docs/images/readme/timeline-deck-pipeline.png" alt="A flowchart with a branching decision"></td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/images/readme/data-deck-charts.png" alt="An area chart and a stacked bar chart side by side"></td>
    <td width="50%"><img src="docs/images/readme/quote-deck-pull-two.png" alt="Three quote cards with attributions"></td>
  </tr>
</table>

Every slide in the [gallery](examples/gallery) comes with its source and a `.pptx` to download.

## More

- [Use your app's shadcn/ui palette](packages/node/docs/theming.md)
- [Generate decks from a server route](packages/export/README.md)
- [Let an agent edit a deck](packages/mcp/README.md)
- [What survives export](docs/COMPATIBILITY.md)

## License

[MIT](LICENSE)
