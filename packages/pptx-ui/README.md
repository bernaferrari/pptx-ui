<p align="center">
  <a href="https://pptx-ui.vercel.app/"><img src="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/docs/images/readme/cover.png" width="100%" alt="PPTX UI — six presentation covers made with React"></a>
</p>

<h1 align="center">Write slides in React. Edit them in PowerPoint.</h1>

<p align="center">
  <a href="https://pptx-ui.vercel.app/">Website</a> ·
  <a href="https://pptx-ui.vercel.app/docs/">Docs</a> ·
  <a href="https://pptx-ui.vercel.app/docs/components/">Components</a> ·
  <a href="#showcase">Showcase</a> ·
  <a href="https://github.com/bernaferrari/pptx-ui/blob/main/packages/mcp/README.md">AI agents</a> ·
  <a href="https://github.com/bernaferrari/pptx-ui">GitHub</a>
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
  <img src="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/docs/images/readme/rides.gif" width="640" alt="Changing Sunday’s count from 104 to 184 makes it the busiest day on the bridge.">
</p>

## Showcase

Each slide below opens a complete PowerPoint deck. Try moving the hand on a timer, recoloring the pear, or changing the festival lineup.

<table>
  <tr>
    <td width="50%">
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/swiss-deck/swiss-deck.pptx"><img src="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/docs/images/readme/swiss.png" alt="Three mechanical timers"></a>
      <br><strong>Takt 60</strong><br>
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/swiss-deck/swiss-deck.pptx">PPTX</a> · <a href="https://github.com/bernaferrari/pptx-ui/blob/main/examples/gallery/swiss-deck/deck.tsx">Source</a>
    </td>
    <td width="50%">
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/editorial-deck/editorial-deck.pptx"><img src="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/docs/images/readme/editorial.png" alt="A pear illustrated with native shapes"></a>
      <br><strong>The spare pear</strong><br>
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/editorial-deck/editorial-deck.pptx">PPTX</a> · <a href="https://github.com/bernaferrari/pptx-ui/blob/main/examples/gallery/editorial-deck/deck.tsx">Source</a>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/studio-deck/studio-deck.pptx"><img src="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/docs/images/readme/studio.png" alt="A purple and yellow music festival poster"></a>
      <br><strong>Offbeat</strong><br>
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/studio-deck/studio-deck.pptx">PPTX</a> · <a href="https://github.com/bernaferrari/pptx-ui/blob/main/examples/gallery/studio-deck/deck.tsx">Source</a>
    </td>
    <td width="50%">
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/midnight-deck/midnight-deck.pptx"><img src="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/docs/images/readme/midnight.png" alt="A chart comparing ferry charging schedules"></a>
      <br><strong>Night current</strong><br>
      <a href="https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/midnight-deck/midnight-deck.pptx">PPTX</a> · <a href="https://github.com/bernaferrari/pptx-ui/blob/main/examples/gallery/midnight-deck/deck.tsx">Source</a>
    </td>
  </tr>
</table>

[Live gallery](https://pptx-ui.vercel.app/#gallery) · [Explore all 10 templates](https://github.com/bernaferrari/pptx-ui/blob/main/docs/TEMPLATES.md) · [Download ZIP](https://raw.githubusercontent.com/bernaferrari/pptx-ui/main/website/public/gallery/templates.zip)

## Export from your app

Import the same `deck.tsx` from a browser or Node application.

```ts
import { toHtml, toPptx } from "pptx-ui";
import deck from "./deck";

const bytes = await toPptx(deck);
const preview = await toHtml(deck);
```

## Choose an output

| Where           | API                                                       | Result                                    |
| --------------- | --------------------------------------------------------- | ----------------------------------------- |
| Browser or Node | `toPptx(deck)`                                            | Editable PowerPoint bytes                 |
| Browser or Node | `toHtml(deck)`                                            | Standalone HTML preview                   |
| Server route    | `toPptxResponse(deck, { filename: "report.pptx" })`       | Downloadable Web response                 |
| Node script     | `renderPresentation(deck, { outputPath: "report.pptx" })` | PowerPoint file, preview, and diagnostics |

Import `renderPresentation` from `pptx-ui/node`. The other functions come from `pptx-ui`.

## Review before sharing

Call `compilePresentation(deck)` to inspect layout diagnostics before export. The [CLI](https://github.com/bernaferrari/pptx-ui/blob/main/packages/cli/README.md) can also render a contact sheet for visual review. For automated edits, the [MCP server](https://github.com/bernaferrari/pptx-ui/blob/main/packages/mcp/README.md) lets an agent inspect a deck, change individual objects, and undo edits.

[Authoring guide](https://github.com/bernaferrari/pptx-ui/blob/main/packages/pptx-ui/docs/authoring.md) · [Themes](https://github.com/bernaferrari/pptx-ui/blob/main/docs/THEMING.md) · [Compatibility](https://github.com/bernaferrari/pptx-ui/blob/main/docs/COMPATIBILITY.md) · [MIT license](https://github.com/bernaferrari/pptx-ui/blob/main/LICENSE)
