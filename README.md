<h1 align="center">PPTX UI</h1>

<p align="center">Write slides in React. Get PowerPoint files people can edit.</p>

<p align="center">
  <a href="https://github.com/bernaferrari/pptx-ui/actions/workflows/verify.yml"><img alt="Verify" src="https://github.com/bernaferrari/pptx-ui/actions/workflows/verify.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="MIT license" src="https://img.shields.io/badge/license-MIT-blue.svg"></a>
</p>

## Example

```tsx
import { Deck, Slide, Table, Text } from "@pptx-ui/node";
import { zincTheme } from "./themes/zinc.ts";

export default (
  <Deck theme={zincTheme}>
    <Slide>
      <Text role="title">Every mix grew better under cover.</Text>
      <Table
        header
        columns={[{ header: "Seed mix" }, { header: "Open bench" }, { header: "Covered" }]}
        rows={[
          ["Meadow", "57", "74"],
          ["Upland", "52", "68"],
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

`dist/deck.pptx` has a real title and a real table you can click into and edit. Nothing in it is a screenshot.

## Getting started

**Using an existing React app?** [Install the alpha packages and export your first slide](docs/GETTING_STARTED.md#add-slides-to-an-existing-react-app).

To preview the example directly in this repository:

```sh
git clone https://github.com/bernaferrari/pptx-ui.git && cd pptx-ui
pnpm install && pnpm build
pnpm exec pptx-ui preview examples/readme.tsx
```

The preview reloads as you edit the file. Next: the [getting started guide](docs/GETTING_STARTED.md).

## Components

`Card` · `Badge` · `Table` · `Chart` · `Flowchart` · `Connector` · `Separator` · `MetricCard` · `HeroSlide` · [and more](packages/components/README.md)

Like [shadcn/ui](https://ui.shadcn.com), themes and components are source you copy into your project and own:

```sh
pptx-ui add zinc-theme
```

<table>
  <tr>
    <td width="50%"><img src="docs/images/readme/data-deck-table.png" alt="Stat cards above a native table"></td>
    <td width="50%"><img src="docs/images/readme/timeline-deck-pipeline.png" alt="A flowchart with a branching decision"></td>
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
