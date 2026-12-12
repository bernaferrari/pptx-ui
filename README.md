# PPTX UI

**Write slides in React. Edit them in PowerPoint.**

[Templates](docs/TEMPLATES.md) · [Components](docs/COMPONENTS.md) · [CLI](packages/cli/README.md) · [AI agents](packages/mcp/README.md)

[![A selection of PowerPoint slides built with PPTX UI](docs/images/readme/banner.png)](examples/gallery)

## From JSX to an editable slide

Save this as `deck.tsx` and run `pptx-ui build`. [Preview the slide](docs/images/readme/example.png) or open `dist/deck.pptx` and edit any cell.

```tsx
import { Deck, Slide, Table, Text } from "pptx-ui";

export default (
  <Deck id="growth">
    <Slide id="trial" style={{ padding: 48, justifyContent: "center" }}>
      <Text id="headline" role="title">
        Every mix grew better under cover.
      </Text>
      <Table
        id="results"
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

## Start with a template

```sh
pptx-ui init my-deck --template swiss
```

[Browse all ten designs](docs/TEMPLATES.md) or [download the editable decks](website/public/gallery/templates.zip).

## Work with an AI agent

Ask your agent to plan a deck, find components, and check the slides before export. The [MCP server](packages/mcp/README.md) also supports targeted edits and undo.

```sh
pptx-ui plan "quarterly board review"
pptx-ui search "revenue growth over time"
```

[API guide](packages/pptx-ui/README.md) · [Compatibility](docs/COMPATIBILITY.md) · [Contributing](CONTRIBUTING.md) · [MIT license](LICENSE)
