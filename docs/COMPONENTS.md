# Components

Slide parts, patterns and themes that export as native, editable PowerPoint objects. The model is shadcn/ui: small parts that read semantic theme tokens, take a `variant` instead of literal colors, and compose freely. Copy any of them into your project from the registry when you want to own the source.

## Find a starting point

Run `pptx-ui guide components` for the full catalog. Choose a component and save its example to a new file.

```sh
pptx-ui guide components Timeline > milestones.tsx
pptx-ui build milestones.tsx --out dist
```

| Goal                                     | Components                                                     |
| ---------------------------------------- | -------------------------------------------------------------- |
| Divide the slide or control spacing      | `Split`, `Center`, `Inset`, `Cluster`, `Spacer`, `AspectRatio` |
| Establish a reading order                | `Eyebrow`, `Heading`, `Paragraph`, `Footnote`                  |
| Highlight a result                       | `Kpi`, `ProgressBar`, `Icon`, `Callout`                        |
| Show milestones, phases or durations     | `Timeline`, `Roadmap`, `Gantt`                                 |
| Compare options or show reporting lines  | `ComparisonTable`, `OrgChart`                                  |
| Explain conversion or changes to a total | `Funnel`, `WaterfallChart`                                     |

Use `pptx-ui add --list` to find source templates and themes. Built-in components need only an import.

## Import

Import primitives, components, themes and their prop types from `pptx-ui`:

```tsx
import { Card, CardTitle, Deck, Slide, createBrandTheme } from "pptx-ui";
```

`pptx-ui/components` exports the same components for code that must not load React. The framework-free runtime (`@pptx-ui/core/jsx`) is an advanced path for adapters and is described in [Architecture](ARCHITECTURE.md#zero-dependency-jsx-runtime). Both produce the same deck tree and the same IDs.

## Build a slide from cards

`Card` is a bordered surface that stacks a header, content and footer. `CardContent` takes the free height, so footers line up across a row of cards.

```tsx
import {
  Badge,
  Card,
  CardContent,
  CardDescription,
  CardFooter,
  CardHeader,
  CardTitle,
  Chart,
  Deck,
  Row,
  Slide,
} from "pptx-ui";

export const deck = (
  <Deck id="store-review" layout="wide">
    <Slide id="sales" title="Weekly sales" style={{ padding: 44 }}>
      <Row id="sales--cards" style={{ flexGrow: 1, gap: 16 }}>
        <Card id="sales--card" style={{ flexGrow: 1, flexBasis: 0 }}>
          <CardHeader id="sales--header">
            <CardTitle id="sales--title">Weekly sales by channel</CardTitle>
            <CardDescription id="sales--description">Thousands of dollars, last four weeks</CardDescription>
          </CardHeader>
          <CardContent id="sales--content">
            <Chart
              id="sales--chart"
              kind="bar"
              stacked
              style={{ flexGrow: 1 }}
              categories={["W1", "W2", "W3", "W4"]}
              series={[
                { name: "In store", values: [212, 220, 205, 231] },
                { name: "Online", values: [38, 41, 47, 52] },
              ]}
            />
          </CardContent>
          <CardFooter id="sales--footer">
            <Badge id="sales--trend" variant="success">
              Online +37%
            </Badge>
          </CardFooter>
        </Card>
      </Row>
    </Slide>
  </Deck>
);
```

| Part                                      | Use it for                                 | Options                                                                           |
| ----------------------------------------- | ------------------------------------------ | --------------------------------------------------------------------------------- |
| `Card`                                    | A bordered surface                         | `variant`: `default` (border and small shadow), `muted`, `ghost`, `inverted`      |
| `CardHeader`, `CardContent`, `CardFooter` | The card's three regions                   | `style`                                                                           |
| `CardTitle`, `CardDescription`            | Heading and muted supporting text          | `style`; both shrink to fit within two or three lines                             |
| `Badge`                                   | A word or two of status, sized to its text | `variant`: `default`, `secondary`, `outline`, `success`, `warning`, `destructive` |
| `Separator`                               | A hairline rule                            | `orientation`, `color` (theme border by default), `thickness` (1 pt)              |

Every part takes an optional `id`. Give one to anything an edit must find by name. A `Badge` named `trend` has its text at `trend--label`.

## Draw a process

`Flowchart` lays nodes out with dagre and draws them as native shapes joined by native connectors. Edges use rounded elbows by default. When a node branches, the main path keeps the forward face and the other branches leave from the node's top and bottom.

```tsx
import { Deck, Flowchart, Slide } from "pptx-ui";

export const deck = (
  <Deck id="review-process" layout="wide">
    <Slide id="process" title="Release process" style={{ padding: 44, justifyContent: "center" }}>
      <Flowchart
        id="flow"
        width={872}
        height={260}
        nodes={[
          { id: "apply", label: "Apply online", shape: "pill" },
          { id: "check", label: "Eligible?", shape: "decision", tone: "warning" },
          { id: "call", label: "Follow-up call" },
          { id: "panel", label: "Panel scoring", tone: "primary" },
        ]}
        edges={[
          { from: "apply", to: "check" },
          { from: "check", to: "panel", label: "yes" },
          { from: "check", to: "call", label: "unclear", dashed: true },
        ]}
      />
    </Slide>
  </Deck>
);
```

| Option                    | Default                   | Notes                                                               |
| ------------------------- | ------------------------- | ------------------------------------------------------------------- |
| `direction`               | `right`                   | `down` for a vertical flow                                          |
| `routing`                 | `elbow`                   | `curved` or `straight`; an edge can override it                     |
| `nodeWidth`, `nodeHeight` | 150, 54 (70 with details) | Node text shrinks with the chart but never below its role's minimum |
| `gap`, `rankGap`          | 28, 64                    | Space between nodes in a rank, and between ranks                    |
| Node `shape`              | `box`                     | `pill` for start and end points, `decision` for a diamond           |
| Node `tone`               | `neutral`                 | `primary`, `accent`, `info`, `warning`, `danger`                    |

A node named `check` in a chart named `flow` is `flow--check`, with its text at `flow--check--label`. For two or three boxes you place yourself, use `Connector` directly. See [Connect nodes with arrows](../packages/pptx-ui/docs/authoring.md#connect-nodes-with-arrows).

## Use a slide pattern

Patterns are whole slides with content budgets.

| Pattern                        | Slide                                                             |
| ------------------------------ | ----------------------------------------------------------------- |
| `TitleSlide`                   | Cover in the theme's colors: eyebrow, title, subtitle, byline     |
| `SectionSlide`                 | Divider on the primary color, with an optional large number       |
| `AgendaSlide`                  | Two to eight numbered entries; `current` highlights where you are |
| `BulletsSlide`                 | Header and one native list of up to seven items, rich or nested   |
| `TwoColumnSlide`               | Header over two columns of anything: text, lists, tables, charts  |
| `ImageTextSlide`               | A full-height image beside a title and a paragraph or bullets     |
| `ComparisonSlide`              | Two options side by side with an optional verdict                 |
| `QuoteSlide`                   | One large quotation with its attribution                          |
| `HeroSlide`                    | A dark brand opener with tags and an optional code panel          |
| `MetricGridSlide`              | Two to four headline numbers under a title                        |
| `PipelineSlide`                | Three or four numbered steps joined by arrows                     |
| `EvidenceGapContributionSlide` | Evidence, gap and contribution side by side, for a research talk  |

Every pattern reads theme tokens only, so it follows your theme, and names its editable text `<id>--title`, `<id>--items-1` and so on. The [patterns gallery deck](../examples/gallery/patterns-deck/deck.tsx) uses all of them in one story. List entries in `BulletsSlide`, `ImageTextSlide` and `ComparisonSlide` are strings, or `{ id, level, content }` when an entry needs emphasis, a link or nesting:

```tsx
<BulletsSlide
  id="findings"
  title="Covered benches grew every mix faster"
  items={[
    {
      id: "meadow",
      content: (
        <>
          Meadow mix: <Strong>+30%</Strong> under cover
        </>
      ),
    },
    { id: "frost", level: 1, content: "Two frost nights took 9% of open benches" },
    "Coastal mix grew the most",
  ]}
/>
```

```tsx
import { Deck, HeroSlide, MetricGridSlide } from "pptx-ui";

export const deck = (
  <Deck id="quarterly" layout="wide">
    <HeroSlide
      id="hero"
      eyebrow="QUARTERLY REVIEW"
      title="Reliability improved while volume doubled."
      description="One semantic source. Native PowerPoint out."
    />
    <MetricGridSlide
      id="metrics"
      eyebrow="RESULTS"
      title="The product contract held."
      metrics={[
        { id: "uptime", value: "99.99%", label: "uptime" },
        { id: "jobs", value: "31", label: "jobs shipped", tone: "accent" },
      ]}
    />
  </Deck>
);
```

### When content does not fit

By default a pattern throws when its content exceeds the budget. `MetricGridSlide`,
`PipelineSlide` and `EvidenceGapContributionSlide` accept two opt-in props:

- `overBudget="split"` spreads extra items over as many slides as the item budget
  needs, balanced so each slide respects the minimum. Later slides get ids
  `metrics--part-2` and titles ending `(2 of 2)`. Text over budget still throws.
- `fallback={(issues) => …}` renders another pattern when content is over budget
  and splitting cannot help.

```tsx
<MetricGridSlide
  id="metrics"
  eyebrow="RESULTS"
  title="Every region beat plan."
  metrics={quarterMetrics}
  overBudget="split"
  fallback={() => (
    <Slide id="metrics" title="Every region beat plan.">
      {/* a table */}
    </Slide>
  )}
/>
```

`chooseByBudget(content, candidates)` renders the first pattern whose budget the
content fits. Use it to step from a spacious layout to a denser one.

The smaller building blocks behind the patterns are exported too: `Surface`, `TextBlock`, `Pill`, `Mark`, `CodeBlock`, `FeatureRow`, `StepCard`, `MetricCard`, `SlideHeader` and `SlideFooter`.

## Pick a theme

Themes are source you own, not library exports. Copy one into your project and change any value:

```bash
pptx-ui add zinc-theme --root .
```

That writes `themes/zinc.ts`. Import it and pass it to the deck: `<Deck theme={zincTheme}>`.

| Registry item    | Look                                                      |
| ---------------- | --------------------------------------------------------- |
| `zinc-theme`     | Neutral, after shadcn/ui's zinc palette, with small radii |
| `research-theme` | Light gray paper with navy ink, for talks and briefings   |
| `midnight-theme` | Dark navy slides with light ink                           |

To start from your own colors, build a theme with `createBrandTheme({ primary, background, … })`. It derives readable text and border colors for you. Components read semantic tokens such as `colors.card`, `colors.border` and `colors.mutedForeground`, so switching the deck's theme restyles every part. To reuse your app's shadcn/ui palette, see [`pptx-ui/shadcn`](../packages/pptx-ui/docs/theming.md).

## Own the source

Copy a component into your project to change it:

```bash
pptx-ui add card --root .
```

The registry includes `card`, `metric-grid`, `quote-layout`, `connector-flow`, `data-table-chart`, `evidence-gap-contribution`, `research-deck` and the three themes.

## Wrap a component

Import a component's props with it so your wrapper accepts the same children.

```tsx
import { Surface, TextBlock, type SurfaceProps } from "pptx-ui";

function Callout(props: SurfaceProps) {
  return <Surface tone="muted" {...props} />;
}

export const note = (
  <Callout id="decision">
    <TextBlock id="decision-text">Open the second location in June.</TextBlock>
  </Callout>
);
```

## Address editable text

Give a component an explicit `id` when a patch or a Studio selection must find the same content after a layout change. Its editable text gets IDs derived from it:

| Component                      | Editable text IDs for a component named `item`                                                                               |
| ------------------------------ | ---------------------------------------------------------------------------------------------------------------------------- |
| `TextBlock`                    | `item`                                                                                                                       |
| `Pill`                         | `item--label`                                                                                                                |
| `Badge`                        | `item--label`                                                                                                                |
| `CodeBlock`                    | `item--code`                                                                                                                 |
| `FeatureRow`                   | `item--mark`, `item--title`, `item--detail`                                                                                  |
| `StepCard`                     | `item--number`, `item--title`, `item--description`. Providing `output` also creates `item--output-label` and `item--output`. |
| `MetricCard`                   | `item--value`, `item--label`, and `item--detail` when supplied                                                               |
| `Flowchart`                    | `item--<node>--label`, and `item--<node>--detail` when supplied                                                              |
| `CardTitle`, `CardDescription` | The `id` you pass                                                                                                            |

These IDs name semantic nodes in DeckSpec. Writing a patch back into a TSX file also needs the source write-back adapter to support that component and operation.
