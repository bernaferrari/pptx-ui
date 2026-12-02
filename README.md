<h1 align="center">PPTX UI</h1>

<p align="center">
  <strong>Write presentations in React. Get PowerPoint files people can edit.</strong>
</p>

<p align="center">
  <a href="https://github.com/bernaferrari/pptx-ui/actions/workflows/verify.yml"><img alt="Verify" src="https://github.com/bernaferrari/pptx-ui/actions/workflows/verify.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="MIT license" src="https://img.shields.io/badge/license-MIT-blue.svg"></a>
  <img alt="Status: alpha" src="https://img.shields.io/badge/status-alpha-orange.svg">
</p>

PPTX UI compiles JSX into native PowerPoint. Every title, table cell, chart and arrow in the exported `.pptx` is a real PowerPoint object, so whoever receives the file can change it in PowerPoint, Keynote or Google Slides. They aren't stuck with a screenshot.

```tsx
import { Deck, Slide, Table, Text, zincTheme } from "@pptx-ui/node";

export const deck = (
  <Deck id="seed-trial" title="Spring seed trial" theme={zincTheme}>
    <Slide id="results" style={{ padding: 64, gap: 10, justifyContent: "center" }}>
      <Text id="eyebrow" role="label">SPRING SEED TRIAL</Text>
      <Text id="finding" role="title" style={{ fontSize: 36 }}>Every mix grew better under cover.</Text>
      <Text id="units" role="body" style={{ margin: [0, 0, 24, 0] }}>Seedlings per 100 seeds sown, April to May.</Text>
      <Table id="counts" header fontSize={20}
        columns={[{ header: "Seed mix", width: 360 }, { header: "Open bench", align: "right" }, { header: "Covered", align: "right" }]}
        rows={[["Meadow mix", "57", "74"], ["Upland mix", "52", "68"], ["Coastal mix", "41", "63"]]} />
    </Slide>
  </Deck>
);
```

<p align="center">
  <img src="docs/images/readme/hero-deck-results.png" alt="The slide that source produces: a label, the headline “Every mix grew better under cover.”, a units line and a three-row table with right-aligned numbers" width="720">
</p>

## Why PPTX UI

- **Native, editable output.** Text stays text and tables stay tables. Charts are real PowerPoint charts with their data embedded. Connectors and shapes are drawn as PowerPoint vector shapes.
- **One layout engine.** Flexbox layout with measured text runs once in points. The HTML preview, the PNG renderer and the PowerPoint export all draw the same geometry.
- **Text that fits, honestly.** Text shrinks to fit only down to the `minFontSize` you declare. If it still doesn't fit, the build reports which node and which slide. A strict build fails instead of shipping overflowing text.
- **Components you own.** Cards, badges, flowcharts and slide patterns work like [shadcn/ui](https://ui.shadcn.com): small parts on semantic theme tokens that you can [copy into your project](packages/components/README.md#own-the-source) and change.
- **Built for agents.** Stable IDs, typed revision-checked patches with undo, and an [MCP server](packages/mcp/README.md) let an agent edit one value without rewriting your deck.

## Gallery

<table>
  <tr>
    <td width="50%"><img src="docs/images/readme/data-deck-table.png" alt="Store results: three stat cards with change badges above a five-row native table with colored change values"></td>
    <td width="50%"><img src="docs/images/readme/timeline-deck-pipeline.png" alt="A flowchart of an application review: a decision diamond branches to a dashed follow-up path and a solid scoring path"></td>
  </tr>
  <tr>
    <td>Cards, badges and a native table · <a href="examples/gallery/data-deck/deck.tsx">source</a> · <a href="website/public/gallery/data-deck/data-deck.pptx?raw=true">.pptx</a></td>
    <td>A flowchart with native connectors · <a href="examples/gallery/timeline-deck/deck.tsx">source</a> · <a href="website/public/gallery/timeline-deck/timeline-deck.pptx?raw=true">.pptx</a></td>
  </tr>
  <tr>
    <td><img src="docs/images/readme/quote-deck-pull-two.png" alt="Three quote cards, each with a topic badge, a quote and an attribution with initials"></td>
    <td><img src="docs/images/readme/data-deck-charts.png" alt="Two chart cards: a stacked area chart of weekly sales and a stacked bar chart of online orders"></td>
  </tr>
  <tr>
    <td>Quote cards · <a href="examples/gallery/quote-deck/deck.tsx">source</a> · <a href="website/public/gallery/quote-deck/quote-deck.pptx?raw=true">.pptx</a></td>
    <td>Native, editable charts · <a href="examples/gallery/data-deck/deck.tsx">source</a> · <a href="website/public/gallery/data-deck/data-deck.pptx?raw=true">.pptx</a></td>
  </tr>
</table>

Every image above is rendered from the linked source by [`scripts/readme-images.mjs`](scripts/readme-images.mjs). Download the `.pptx` and click anything: it's editable. More in [`examples/gallery`](examples/gallery).

## Quick start

PPTX UI is in alpha and not yet on npm. Run it from a checkout with **Node.js 22.22.2+ or 24.15+** and **pnpm 10.33**:

```sh
git clone https://github.com/bernaferrari/pptx-ui.git
cd pptx-ui
pnpm install --frozen-lockfile
pnpm build
```

Build the seed-trial slide above:

```sh
pnpm exec pptx-ui build examples/gallery/hero-deck/deck.tsx --out dist --name seed --strict
```

Open `dist/seed.pptx`. The build also writes `seed.html` (a preview), a layout snapshot, an object manifest and diagnostics. For a live preview that reloads as you edit the source:

```sh
pnpm exec pptx-ui preview examples/gallery/hero-deck/deck.tsx
```

To start your own deck with scripts and agent instructions, run `pnpm exec pptx-ui init my-deck`. The [getting started guide](docs/GETTING_STARTED.md) walks through a first deck.

## Components

Compose slides from small parts, the way you would with shadcn/ui:

```tsx
<Card id="sales">
  <CardHeader id="sales--header">
    <CardTitle id="sales--title">Weekly sales by channel</CardTitle>
    <CardDescription id="sales--description">Thousands of dollars</CardDescription>
  </CardHeader>
  <CardContent id="sales--content">
    <Chart id="sales--chart" kind="bar" stacked categories={weeks} series={channels} />
  </CardContent>
  <CardFooter id="sales--footer">
    <Badge id="sales--trend" variant="success">Online +37%</Badge>
  </CardFooter>
</Card>
```

Draw a process with `Flowchart`, which lays it out with dagre and exports native shapes and connectors:

```tsx
<Flowchart
  id="flow"
  nodes={[
    { id: "apply", label: "Apply online", shape: "pill" },
    { id: "check", label: "Eligible?", shape: "decision" },
    { id: "panel", label: "Panel scoring" },
    { id: "call", label: "Follow-up call" },
  ]}
  edges={[
    { from: "apply", to: "check" },
    { from: "check", to: "panel", label: "yes" },
    { from: "check", to: "call", label: "unclear", dashed: true },
  ]}
/>
```

Also included: `Badge`, `Separator`, `MetricCard`, `StepCard`, whole-slide patterns (`HeroSlide`, `MetricGridSlide`, `PipelineSlide`) and `Connector` for arrows between any two nodes, routed straight, as rounded elbows or as curves, with Figma-style open arrowheads. Themes include `zincTheme`, `researchTheme`, `midnightTheme` and `createBrandTheme`. See the [components guide](packages/components/README.md).

## Bring your theme

Text roles (`title`, `body`, `caption`…) give a deck a consistent hierarchy. `defineTheme` changes a role across the deck or adds your own. [Typography](packages/node/docs/typography.md).

If your app already uses shadcn, `importShadcnTheme` reads its stylesheet, and classes such as `bg-card` and `text-muted-foreground` resolve to presentation colors in both the preview and the export. It supports OKLCH, light and dark palettes, radii and custom color aliases. Unsupported utilities are reported, never silently dropped. [Theming](packages/node/docs/theming.md) · [Supported utilities](docs/TAILWIND.md).

## Generate decks in your app

Fill a deck with application data on the server and return it as a download. The same route works behind React, Vue, Angular or Solid apps.

```js
import { Deck, Slide, Text, renderToPptx } from "@pptx-ui/export";

export async function GET() {
  const deck = Deck({ id: "report", children: Slide({
    id: "attendance", style: { padding: 48 },
    children: Text({ id: "headline", role: "title", children: "610 library visits this week" }),
  }) });
  const { bytes, mediaType } = await renderToPptx(deck);
  return new Response(bytes, { headers: {
    "Content-Type": mediaType,
    "Content-Disposition": 'attachment; filename="report.pptx"',
  } });
}
```

This uses the plain-JavaScript API, so no JSX build step is needed. [App integration guide](packages/export/README.md) · [Weekly report example](packages/export/examples/weekly-report.mjs).

## Work with an agent

The authoring guide ships with the package, so its examples match the installed version. Run `pnpm exec pptx-ui guide` to read it.

Ask an agent for a specific edit, such as "Change Meadow's covered count to 76". It can:

1. look up the table's stable ID;
2. patch that value against the current revision;
3. render the slide to check the result;
4. keep the inverse patch for undo.

A stale revision is rejected, so an agent never overwrites changes it hasn't read. With MCP, run `pptx-ui mcp` and call `read_guide`. [MCP tools](packages/mcp/README.md) · [Editing guide](packages/node/docs/editing.md).

## Packages

| Package | What it does |
| --- | --- |
| [`@pptx-ui/node`](packages/node/README.md) | The main entry point: React primitives, components, themes and `renderPresentation` |
| [`@pptx-ui/export`](packages/export/README.md) | `renderToPptx` for plain JavaScript and server routes |
| [`@pptx-ui/components`](packages/components/README.md) | Cards, badges, flowcharts, slide patterns and themes |
| [`@pptx-ui/cli`](packages/cli/README.md) | `pptx-ui build`, `preview`, `lint`, `add`, `init` and `mcp` |
| [`@pptx-ui/mcp`](packages/mcp/README.md) | The MCP server for agents |
| [`@pptx-ui/tailwind`](docs/TAILWIND.md) | Tailwind and shadcn theme import |
| [`@pptx-ui/core`](packages/core/README.md) | The deck tree, themes, patches and lint, with no renderer inside |
| `layout`, `text`, `render-pptx`, `render-html`, `render-image` | Layout, text measurement and the three renderers |

## What survives export?

Text, tables, charts, shapes and connectors stay editable. Fonts and native charts can look slightly different from one viewer to another. The `portable` profile converts risky image formats and records every conversion in the manifest. PowerPoint, Google Slides and Keynote results are recorded as unverified until the [viewer matrix](docs/VIEWER_VALIDATION.md) has run against them, so check the file in your audience's app. [Compatibility profiles](docs/COMPATIBILITY.md) · [Renderer details](packages/node/docs/renderer-conformance.v1.json).

## Contributing

`pnpm verify` builds every package and runs the compiler, renderer and example suites. Architecture changes start with an ADR in [`docs/decisions`](docs/decisions). Agents working in this repository follow [AGENTS.md](AGENTS.md). [Contributing](CONTRIBUTING.md) · [Architecture](docs/ARCHITECTURE.md) · [Roadmap](docs/ROADMAP.md).

## License

[MIT](LICENSE)
