# PPTX UI

Write a presentation in React or plain JavaScript and export an editable PowerPoint. Use components for the parts you repeat, keep the content in version control, and give people a `.pptx` they can change in their usual presentation app.

![A four-beat rhythm lesson with red drums on beats one and three and resting drums on beats two and four](docs/images/rhythm-room.png)

This slide came from one `Beat` component rendered four times. The sticks, drumheads and labels are ordinary PowerPoint objects. [Download the editable slide](docs/images/rhythm-room.pptx?raw=true) · [Read the slide source](packages/node/docs/illustration.tsx).

Start with the [getting started guide](docs/GETTING_STARTED.md). To browse the searchable component reference locally, run `pnpm website:dev` after the build below and open **Docs** on the landing page. Each component page includes a TSX example and its typed props.

## Export your first slide

For the **alpha**, start from a checkout with **Node.js 22.22.2+ or 24.15+ LTS** and **pnpm 10.33.0**. Run these commands at the repository root to make your own copy of the rhythm lesson and export the slide pictured above.

```sh
pnpm install --frozen-lockfile
pnpm build
cp packages/node/docs/illustration.tsx rhythm.tsx
pnpm exec pptx-ui build rhythm.tsx --out dist --name rhythm --strict
```

Open `dist/rhythm.pptx`. In PowerPoint, select a drumstick or change one of the beat labels. To change the source, start the live preview, open the local URL it prints and edit the instruction in `rhythm.tsx`. Run the build command again when you want a new PowerPoint file.

```sh
pnpm exec pptx-ui preview rhythm.tsx
```

The export also writes `rhythm.html`, a layout in points, an object manifest and diagnostics. A layout error fails the strict build. Use the reported slide and element IDs to find the source.

## Add a PowerPoint download to your app

React, Vue, Angular and Solid apps can use the same Node route. Keep a deck template on the server, fill it with application data, and return the bytes as a download. A week picker or dashboard filter can change the report with an ordinary link.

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

The [working weekly report route](packages/export/examples/weekly-report.mjs) builds an editable table for the selected week. The [app integration guide](packages/export/README.md) shows the link for each framework and a complete Node script. If your deck uses React components or hooks, import the same function from `@pptx-ui/node`.

## Write a slide from data

Save this as `trials.tsx` beside `rhythm.tsx`. The compiler turns the rows into a native PowerPoint table. A reader can edit an individual cell after you send the file.

```tsx
import { Deck, Slide, Table, Text } from "@pptx-ui/node";

const counts = [["Meadow", "57", "74"], ["Upland", "52", "68"]];

export const deck = (
  <Deck id="seed-trial" title="Spring seed trial" layout="wide">
    <Slide id="results" style={{ padding: 52, gap: 24 }}>
      <Text id="finding" role="title">Both mixes gained under cover.</Text>
      <Text id="units" role="body">Seedlings per 100 seeds sown</Text>
      <Table id="seedlings" header fontSize={20} style={{ height: 176 }}
        columns={[{ header: "Seed mix" }, { header: "Open bench" }, { header: "Covered bench" }]}
        rows={counts} />
    </Slide>
  </Deck>
);
```

```sh
pnpm exec pptx-ui build trials.tsx --out dist --name trials --strict
```

The [three-slide briefing](packages/node/docs/briefing.tsx) uses the same data in a complete presentation. For reusable layouts, browse the [gallery decks](examples/gallery) and [source registry](registry/registry.json). Registry components are copied into your project so you can change them.

## Bring your theme

Choose `role="title"`, `"body"` or `"caption"` to give text a consistent hierarchy. Use `defineTheme` to change a role across the deck or add one of your own, such as an italic `quote`. The same theme works with React and plain JavaScript. [Type scale and worked slide](packages/node/docs/typography.md).

If your app uses shadcn, point `importShadcnTheme` at its stylesheet and pass the resulting config to the `Tailwind` wrapper. Classes such as `bg-background`, `text-primary-foreground` and `fill-brand` then resolve to presentation colors in both preview and export. The importer supports OKLCH, light and dark palettes, radii and custom Tailwind color aliases. The CLI reports unsupported utilities. [Copy the complete shadcn example](packages/node/docs/theming.md) · [Supported utilities](docs/TAILWIND.md).

## Work with an agent

The authoring guide ships with the package, so the examples and commands match the installed version. From the checkout, run `pnpm exec pptx-ui guide`. In an installed deck project, run `npm exec -- pptx-ui guide`. For a new project with its own `deck.tsx`, package scripts and agent instructions, run `pnpm exec pptx-ui init examples/my-deck` from the checkout and follow the generated README.

Give an agent a specific edit such as “Change the first sowing to 18 trays.” It can look up the quantity’s ID, patch that value against the current revision, render the affected slide and retain the inverse for undo. For a TSX deck, persist the changed value in the source and rebuild. MCP clients can launch `pptx-ui mcp` from the installed CLI and call `read_guide` to discover the same workflow. [Installed guide](packages/node/docs/llms.txt) · [One-slide editing example](packages/node/docs/editing.md).

## Other ways to use PPTX UI

| If you want to… | Start here |
| --- | --- |
| Generate presentations in a Node job | [Render a deck with one function](packages/node/README.md) |
| Build a deck from JSON or use another framework | [Plain JavaScript and the framework-independent deck tree](packages/core/README.md) |
| Compose slides with React components | [React authoring contract](packages/react/README.md) and [components: cards, flowcharts, slide patterns and themes](packages/components/README.md) |
| Review a deck and try visual edits locally | [Experimental Studio quickstart](docs/STUDIO_QUICKSTART.md) |

## What survives export?

Text, tables, charts and supported shapes remain editable. The HTML preview and PowerPoint export share measured layout geometry. Fonts and native charts can render differently across viewers. The `portable` profile converts risky image formats and records the conversions in the manifest. Check the exported file in your audience’s viewer. [Compatibility profiles](docs/COMPATIBILITY.md) · [Renderer details](packages/node/docs/renderer-conformance.v1.json) · [Viewer validation](docs/VIEWER_VALIDATION.md).

## Contribute

Run `pnpm verify` for the compiler and example suite. For a release candidate, `pnpm release:check` also exercises Studio in a browser, checks production dependencies and installs the packed packages in a clean consumer. [Contributing](CONTRIBUTING.md) · [Release checklist](docs/RELEASING_STUDIO.md) · [MIT license](LICENSE).
