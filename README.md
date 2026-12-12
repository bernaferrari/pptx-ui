<p align="center">
  <a href="https://pptx-ui.vercel.app/"><img src="docs/images/readme/cover.png" width="100%" alt="PPTX UI — six presentation covers made with React"></a>
</p>

<h1 align="center">Write slides in React. Edit them in PowerPoint.</h1>

<p align="center">
  <a href="https://pptx-ui.vercel.app/">Website</a> ·
  <a href="https://pptx-ui.vercel.app/docs/">Docs</a> ·
  <a href="https://pptx-ui.vercel.app/docs/components/">Components</a> ·
  <a href="#showcase">Showcase</a> ·
  <a href="packages/mcp/README.md">AI agents</a> ·
  <a href="https://www.npmjs.com/package/pptx-ui">npm</a>
</p>

PPTX UI turns React components into `.pptx` files. Your team can edit the text, change the chart data, and rearrange the shapes in PowerPoint.

## Quick start

```sh
npm install pptx-ui react react-dom
npm install -D @pptx-ui/cli
```

Save this as `deck.tsx` and run `npx pptx-ui build`.

```tsx
import { Chart, Deck, Slide, Text } from "pptx-ui";

const rides = [42, 65, 58, 82, 74, 158, 104];

export default (
  <Deck id="city">
    <Slide id="bridge" background="#EEE9FF" style={{ padding: 48, gap: 32 }}>
      <Text id="title" role="title" style={{ fontSize: 54, color: "#241547" }}>
        Bikes across the bridge
      </Text>
      <Chart
        id="traffic"
        kind="bar"
        categories={["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]}
        series={[{ name: "Rides", values: rides, color: "#6034E9" }]}
        style={{ height: 320 }}
      />
    </Slide>
  </Deck>
);
```

Open **`dist/deck.pptx`** in PowerPoint. Select the chart, choose **Edit Data**, and change Sunday’s count from 104 to 184. Or run `npx pptx-ui dev` and change the last value in `rides` to see it update in your browser.

<p align="center">
  <img src="docs/images/readme/rides.gif" width="640" alt="Changing Sunday’s count from 104 to 184 makes it the busiest day on the bridge.">
</p>

## Showcase

Each slide below opens a complete PowerPoint deck. Try moving the hand on a timer, recoloring the pear, or changing the festival lineup.

<table>
  <tr>
    <td width="50%">
      <a href="website/public/gallery/swiss-deck/swiss-deck.pptx?raw=true"><img src="docs/images/readme/swiss.png" alt="Three mechanical timers"></a>
      <br><strong>Takt 60</strong><br>
      <a href="website/public/gallery/swiss-deck/swiss-deck.pptx?raw=true">PPTX</a> · <a href="examples/gallery/swiss-deck/deck.tsx">Source</a>
    </td>
    <td width="50%">
      <a href="website/public/gallery/editorial-deck/editorial-deck.pptx?raw=true"><img src="docs/images/readme/editorial.png" alt="A pear illustrated with native shapes"></a>
      <br><strong>The spare pear</strong><br>
      <a href="website/public/gallery/editorial-deck/editorial-deck.pptx?raw=true">PPTX</a> · <a href="examples/gallery/editorial-deck/deck.tsx">Source</a>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <a href="website/public/gallery/studio-deck/studio-deck.pptx?raw=true"><img src="docs/images/readme/studio.png" alt="A purple and yellow music festival poster"></a>
      <br><strong>Offbeat</strong><br>
      <a href="website/public/gallery/studio-deck/studio-deck.pptx?raw=true">PPTX</a> · <a href="examples/gallery/studio-deck/deck.tsx">Source</a>
    </td>
    <td width="50%">
      <a href="website/public/gallery/midnight-deck/midnight-deck.pptx?raw=true"><img src="docs/images/readme/midnight.png" alt="A chart comparing ferry charging schedules"></a>
      <br><strong>Night current</strong><br>
      <a href="website/public/gallery/midnight-deck/midnight-deck.pptx?raw=true">PPTX</a> · <a href="examples/gallery/midnight-deck/deck.tsx">Source</a>
    </td>
  </tr>
</table>

[Live gallery](https://pptx-ui.vercel.app/#gallery) · [Explore all 10 templates](docs/TEMPLATES.md) · [Download ZIP](website/public/gallery/templates.zip?raw=true)

## Put an export button in your app

Reuse the same component in a browser, a Node script, or a server route. For a download endpoint, return a standard Web response.

```ts
import { toPptxResponse } from "pptx-ui";
import deck from "./deck";

export const GET = () => toPptxResponse(deck, { filename: "bridge.pptx" });
```

For a client-side download, `toPptx(deck)` returns the file bytes. Use `toHtml(deck)` for a standalone preview.

## Build a slide library

- **Compose layouts.** Put a chart beside its takeaway with `Split`, pair a metric with its trend using `Kpi`, or map a schedule with `Gantt`. [Explore the components](docs/COMPONENTS.md).
- **Share a visual identity.** Define colors, type, and spacing once. Reuse the [theme](docs/THEMING.md) across decks or [import your shadcn palette](packages/pptx-ui/docs/theming.md).
- **Catch layout problems early.** Run `npx pptx-ui lint` to find overflowing text, overlaps, and low contrast. Check [viewer compatibility](docs/COMPATIBILITY.md) before sharing.

## Work with an AI agent

Give an agent a brief or ask it to change one number in an existing presentation. The [MCP server](packages/mcp/README.md) exposes slide IDs, checks revisions before edits, and supports undo.

```sh
npx pptx-ui plan "quarterly board review"
npx pptx-ui search "revenue growth over time"
npx pptx-ui preview --contact-sheet
```

Use `plan` for a suggested outline and `search` to find matching components. Once you have a deck, `preview` renders the slides together for visual review.

---

[API guide](packages/pptx-ui/README.md) · [CLI reference](packages/cli/README.md) · [Contributing](CONTRIBUTING.md) · [MIT license](LICENSE)
