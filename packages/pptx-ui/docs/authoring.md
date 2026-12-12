# Author a deck

Import deck primitives, `<Tailwind>`, themes and slide patterns from `pptx-ui`. If an existing deck starts with `/** @jsxImportSource @pptx-ui/core */`, it uses the framework-free runtime: keep that file's imports from `@pptx-ui/core/jsx` and `pptx-ui/components` rather than mixing the two in one file.

## Choose a component

Run `pptx-ui guide components` and pick a name. For example, `pptx-ui guide components Split` prints a TSX deck that places two children side by side. Use a `Column` to put several elements on either side. Use `Timeline` for dated events, `Roadmap` for phases, `Gantt` for scheduling and `ComparisonTable` for decisions. Preserve stable IDs when replacing sample content. Image examples require the named local assets.

## Choose a starting point

For a teaching or demonstration deck, open `pptx-ui guide illustration` first. Its four drums are built from the same editable drawing. Sketch the thing the audience should recognize and show how it changes. Make the opening legible as a thumbnail. When you teach a rule, let the reader try it against a picture before revealing the answer. Use words the audience would say aloud.

For a decision, results update or proposal, use the briefing below.

## Compose a briefing

Read `npm exec -- pptx-ui guide example` for a complete three-slide source. To start from it in an empty project, redirect the output to `deck.tsx`. Choose an ink, paper and accent suited to the subject. Keep the example’s type hierarchy and adapt the composition: an exact quote can carry a slide on its own.

- Give each slide one job. For a decision, state the ask once, show the evidence, then give the practical details. For a lesson, name the activity, show an example and let the audience try the idea. Read any sequence named in the title against the numbered steps in order. Use the same verbs as the instructions people will follow. Choose a structure that fits what the audience came to do.
- On a wide canvas, a 48–58 pt display headline, a 32–40 pt evidence title and 18–23 pt supporting text give the eye a clear reading order. For a one-line title, let the text measure its own height so its subtitle stays close. If the title wraps, keep related words together. Use one accent for a meaningful number or comparison and a shared outer margin.
- For a few exact before/after values, a native `Table` lets readers compare each pair directly. Put units above the table or in its headings. Omit all column widths for equal columns. If specifying widths, their sum must fit the table frame after slide padding and any enclosing gaps. Label any threshold line with its value and unit. Read the chart at presentation size.
- Keep each changeable instruction or quantity on its owning slide. Refer to the decision elsewhere without repeating that value. Distinguish observed results from targets. Add tasks, owners and deadlines only when the brief supplies them.
- Inspect the three slides together. If a short body hugs the header and the lower half is empty, center the body as a group in the remaining space. For neighboring cards of unequal height, use the [centered row of steps](#center-a-row-of-steps) and check that the heading tops line up in the export. Omit captions and footers that only repeat the headline or explain a missing fact.

## A minimal React deck

Save this as `deck.tsx`. Both the named `deck` export and a default export are supported.

```tsx
import { Deck, MetricGridSlide } from "pptx-ui";

export const deck = (
  <Deck id="quarterly-review" layout="wide">
    <MetricGridSlide
      id="results"
      eyebrow="QUARTERLY REVIEW"
      title="Renewals grew in both regions."
      metrics={[
        { id: "west", label: "West renewals", value: "82%" },
        { id: "east", label: "East renewals", value: "76%" },
      ]}
    />
  </Deck>
);
```

Give each repeated item a content-owned ID. Moving the West metric to the second position keeps its value at `results--metric-west--value`. The slide title is `results--header--title`.

## Choose elements

- Use `Row` and `Column` to arrange content in flow. Numeric lengths and font sizes are in points. Use `style={{ gap: 16 }}` for spacing between children.
- Give editable `Text` an explicit ID. The built-in roles are `display`, `title`, `heading`, `body`, `caption`, `label` and `mono`. Use `label` for an eyebrow above a title. For a deck-wide type change or a custom role, see [Typography](./typography.md). For a deliberate line break, use a newline string such as `<Text id="hours">Monday{"\n"}10 am</Text>`. If text overflows, shorten it or allocate more room. Keep its declared minimum font size.
- Use `Table` for cell data and `Chart` for numeric series so the exported PowerPoint objects remain editable. Use `Image` for an actual image: a project-relative path, or `import logo from "./logo.png"` (add `/// <reference types="pptx-ui/assets" />` for the module type). A remote `https:` image downloads only when the build allows its host with `remoteImages` or `--allow-image-host`; pin it with `integrity="sha256-…"`.
- For a translucent card behind text, set `backgroundOpacity` (or `bg-card/80`) rather than `opacity`, which fades the text too. Text over a photograph is contrast-checked against the photo's pixels; if it fails, put it on such a card.
- For a reusable React wrapper, import its prop type alongside the component, such as `Surface` and `SurfaceProps`. The installed TypeScript declarations list the supported props and values.

## Emphasize words and write lists

Put `Strong`, `Em`, `Link` or `Span` inside `Text` to change part of a sentence. A run changes color, weight, italic, underline, strike-through or font family; size and spacing stay on the `Text`, so the measured lines match the export.

```tsx
import { Link, List, ListItem, Span, Strong, Text } from "pptx-ui";

<Text id="takeaway" role="body">
  Renewals grew <Strong>23%</Strong> in <Span style={{ color: "#2A9D90" }}>EMEA</Span>.
  See the <Link href="https://example.com/q3">Q3 report</Link>.
</Text>

<List id="next-steps">
  <ListItem>Expand the <Strong>Pacific</Strong> team</ListItem>
  <ListItem level={1}>Two account managers by March</ListItem>
  <ListItem>Retire legacy SKUs</ListItem>
</List>
```

A `List` is one native text box with real PowerPoint bullets; pass `ordered` (and optionally `start`) for numbers. `level` nests an item up to four levels deep. A newline inside a `ListItem` breaks the line without starting a new item. Set `style={{ paragraphGap, listIndent }}` to change the spacing between items or the hanging indent. Links accept `https:`, `http:` and `mailto:` URLs.

## Compose with type and native shapes

Keep a quotation and its attribution in the same `Column` with a small `gap` (start at 8 pt). Let each `Text` measure its own height. A fixed-height quote box can leave several lines of empty space above the name. Center the enclosing group when the quotation should occupy the middle of the slide.

Keep a time or quantity intact with a nonbreaking space, for example `{"10\u00a0am"}`. It can move to the next line as a unit. Give the complete phrase enough width. For a display quantity that must fit on one line, set `style={{ maxLines: 1 }}`, keep its font minimum and give it horizontal space. The build will flag a value that cannot fit; the export preserves a successfully fitted single line.

Read `npm exec -- pptx-ui guide illustration` for a runnable visual lesson. Its small React component draws each state from data using editable native shapes. Use a flow layout for the page and local point coordinates for the parts of a drawing. Give the audience a recognizable picture of the subject. Build its silhouette once, then vary the traits that carry meaning. Put the distinguishing feature in the drawing itself. Cover the captions and check whether the difference is still visible. For a centered caption under a drawing, use `alignSelf: "stretch"` and `textAlign: "center"`. The full column width gives PowerPoint and LibreOffice room for different font metrics.

The exact `Shape.kind` values are `rect`, `roundRect`, `ellipse`, `triangle`, `diamond`, `hexagon`, `arc` and `chevron`. For example, `<Shape id="station" kind="diamond" fill="#A84A29" style={{ width: 54, height: 54 }} />` stays editable. Pair symbols with a short name when their meaning needs explaining. Repeat a motif where it helps the audience recognize a relationship.

## Build an evidence slide

This slide can go inside the example deck. Add `Chart`, `Slide` and `Text` to the React import.

```tsx
<Slide id="requests" title="Service requests" style={{ padding: 42, gap: 14 }}>
  <Text id="requests-title" role="title">
    Requests rose each week.
  </Text>
  <Chart
    id="requests-chart"
    kind="bar"
    categories={["Week 1", "Week 2", "Week 3"]}
    series={[{ name: "Requests", values: [24, 36, 48], color: "#176B68" }]}
    showLegend={false}
    style={{ height: 275 }}
  />
  <Text id="requests-note" role="body">
    Volume doubled from 24 to 48 requests.
  </Text>
</Slide>
```

Use `kind` to choose `bar`, `line`, `area`, `pie`, `doughnut` or `scatter`. Each series has a `name`, numeric `values` in category order and an optional `color`. Give the chart itself an ID. A legend earns its space when the reader needs to distinguish series.

The default wide slide is 960 × 540 points with 42 points of padding. Set slide padding once. Margin and padding accept a number in points, `[vertical, horizontal]` or `[top, right, bottom, left]`. A full-height child with another large padding reduces the space left for the plot and text. In a row of unequal columns, `flexBasis: 0` with `flexGrow: 2` and `flexGrow: 1` shares the remaining width after gaps.

## Load data in a component

A component may be `async`. `toPptx`, `renderPresentation` and `pptx-ui build` wait for every async component before layout, and siblings load in parallel:

```tsx
async function RevenueSlide() {
  const revenue = await loadRevenue();
  return (
    <Slide id="revenue" title="Revenue">
      <Text id="revenue-total" role="title">
        {revenue.total}
      </Text>
    </Slide>
  );
}
```

`React.lazy` and `<Suspense>` also work. The fallback never appears in the deck. A rejected promise stops the build with its message.

## Connect nodes with arrows

`Connector` joins two nodes by ID and exports as one native PowerPoint line. The defaults read well on a slide: a 2 pt line in the theme's muted ink with round caps, an open chevron at the end, and a 4 pt gap between each end and its node. Heads scale with `width`, so `width={3}` gives a bolder line and a bolder head.

```tsx
<Connector id="review-to-board" from={{ node: "review" }} to={{ node: "board" }} />
<Connector id="loop-back" from={{ node: "board", point: "bottom" }} to={{ node: "review", point: "bottom" }} routing="elbow" dash="dash" label="revise" />
```

- Leave `point` out and each end attaches to the side that faces the other node. Set `top`, `bottom`, `left` or `right` to choose one.
- `routing` is `straight` (default), `elbow` (right angles with rounded bends; set `radius`, default 10, or 0 for square) or `curved` (one smooth S-curve).
- `endArrow` and `beginArrow` take `arrow` (open chevron, the default end), `triangle` (filled), `stealth`, `diamond`, `oval` or `none`. `arrowSize` is `sm`, `md` or `lg`.
- `dash` is `solid`, `dash` or `dot`. Dots come out round.
- `gap` sets the clearance at both ends; `from.gap` or `to.gap` overrides one end.
- For a whole process diagram, use `Flowchart` from the components package. It lays the nodes out and draws these connectors for you.

## Center a row of steps

On a slide with a title and several steps, center the group in the space below the title. Give the enclosing `Column` `style={{ flexGrow: 1, justifyContent: "center" }}`. Inside it, give the `Row` `style={{ gap: 28, alignItems: "start" }}` and let the row take its content height. Start each step column at the top with `flexBasis: 0` and `flexGrow: 1`. Use this same pair of containers for a large quantity beside handoff instructions. Labels and headings then share a top edge even when one description wraps to three lines. If headings wrap, reserve the same heading height in each column to align the descriptions too.

## Verify the output

In a new scaffold, run `npm run typecheck` to check JSX prop names and value types. Then run `npm exec -- pptx-ui build deck.tsx --out dist` to check the compiled geometry. A build with errors exits 1 and writes no `.pptx`, but it still writes the HTML preview (offending frames outlined in red) and the diagnostics sidecar. Inspect the reported node and slide, make the correction, and build again. `--allow-errors` writes the `.pptx` anyway when you need a draft.

Read every instruction on the rendered slides against the brief. For example, “The team answered 40 calls a day” reports a measurement. “Answer 40 calls a day” sets a quota and needs its own source. Remove unrequested targets, promises and steps. If a footer repeats something the audience just read, remove it.

Read `dist/deck.diagnostics.json` and resolve warnings too. A low-contrast credit or caption needs a readable ink color on its actual background. Open `dist/deck.html` and inspect the exported `dist/deck.pptx` or a viewer-rendered PDF at normal reading size. Check that the takeaway and exact figures are legible, the chart uses the available space, and each slide adds information. The manifest lists the slide objects. With LibreOffice and Poppler installed, run the following from the project directory. Inspect each PNG before freezing the first draft, especially the last table column, headline breaks and text on tinted backgrounds.

```sh
mkdir -p review
soffice --headless --convert-to pdf --outdir review dist/deck.pptx
pdftoppm -png -scale-to 960 review/deck.pdf review/slide
```

Record a viewer as verified only after opening the deck in that viewer.

## Reveal objects as the presenter advances

Give the objects explicit IDs and list them on the slide in click order.

```tsx
<Slide id="forecast" reveals={[["forecast-number", "units"], ["decision"]]}>
  <Text id="question">What should we budget?</Text>
  <Text id="forecast-number">$720,000</Text>
  <Text id="units">Forecast for Q4</Text>
  <Text id="decision">Approve the hiring plan.</Text>
</Slide>
```

The first click reveals the number and units together. The second reveals the decision. All objects occupy their final layout positions from the start. Target a container ID to reveal its contents together. Each ID may occur only once, and a step cannot target both a container and its descendant.

Set the deck’s `compatibility="native"` for PowerPoint Appear effects on one slide. The default `portable`, `google-slides-safe` and `powerpoint-safe` profiles export a separate editable slide for each visible state. HTML previews show the states in order. Use explicit table pages if a slide needs both pagination and reveals. This API supports click-to-appear only.
