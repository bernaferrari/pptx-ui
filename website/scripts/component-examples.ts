// TSX fragments imported from pptx-ui and checked when the docs build.
export const componentExamples: Record<string, readonly [string, string]> = {
  Deck: [
    "Set the title and canvas for a presentation.",
    `<Deck id="survey" title="Spring survey" layout="wide">
  <Slide id="cover" />
</Deck>`,
  ],
  Slide: [
    "Start a new PowerPoint slide and set its content margins.",
    `<Slide id="cover" style={{ padding: 48 }}>
  <Text id="title" role="title">
    Spring survey
  </Text>
</Slide>`,
  ],
  Text: [
    "Add editable text. Choose a role for its typography and keep an ID for later edits.",
    `<Text id="finding" role="title">
  Swifts returned two weeks earlier.
</Text>`,
  ],
  Box: [
    "Give a region padding, a background, or a place in the slide layout.",
    `<Box id="inset" style={{ padding: 24 }}>
  <Text id="caption">Counts at dusk</Text>
</Box>`,
  ],
  Column: [
    "Arrange children from top to bottom with a gap in points.",
    `<Column id="legend" style={{ gap: 12 }}>
  <Text id="east">East bank</Text>
  <Text id="west">West bank</Text>
</Column>`,
  ],
  Row: [
    "Arrange children from left to right. Use alignItems to set their vertical alignment.",
    `<Row id="labels" style={{ gap: 24, alignItems: "start" }}>
  <Text id="east">East bank</Text>
  <Text id="west">West bank</Text>
</Row>`,
  ],
  Stack: [
    "Create a positioning context for intentional overlays.",
    `<Stack id="stack" style={{ gap: 8 }}>
  <Text id="species">Swift</Text>
  <Text id="count">32 sightings</Text>
</Stack>`,
  ],
  Grid: [
    "Distribute items across equal-width columns.",
    `<Grid id="sites" columns={2} columnGap={20}>
  <Text id="north">North</Text>
  <Text id="south">South</Text>
</Grid>`,
  ],
  Group: [
    "Group related nodes into one layout region. Each child exports as a separate PowerPoint object.",
    `<Group id="marker">
  <Shape
    id="point"
    kind="ellipse"
    style={{ width: 16, height: 16 }}
  />
</Group>`,
  ],
  Shape: [
    "Draw a native editable shape.",
    `<Shape
  id="marker"
  kind="ellipse"
  fill="#25634A"
  style={{ width: 24, height: 24 }}
/>`,
  ],
  Line: [
    "Draw a line with an editable stroke.",
    `<Line
  id="baseline"
  color="#25634A"
  width={2}
  style={{ width: 200 }}
/>`,
  ],
  Connector: [
    "Join two nodes by ID. Sides are picked automatically, the line stops short of each node, and bends are rounded.",
    `<Connector
  id="migration"
  from={{ node: "winter" }}
  to={{ node: "summer" }}
  routing="elbow"
  label="April"
/>`,
  ],
  Image: [
    "Place a local image with an accessible description and a defined size.",
    `<Image
  id="field-photo"
  src="./river.jpg"
  alt="Sand martins above the river"
  fit="cover"
  style={{ width: 320, height: 180 }}
/>`,
  ],
  Notes: ["Add speaker notes to a slide.", `<Notes>Ask the group which site they visited last spring.</Notes>`],
  Table: [
    "Export rows and columns as editable PowerPoint cells.",
    `<Table
  id="counts"
  header
  columns={[{ header: "Site" }, { header: "Birds" }]}
  rows={[
    ["East bank", "32"],
    ["West bank", "19"],
  ]}
/>`,
  ],
  Chart: [
    "Plot categories and series with editable data.",
    `<Chart
  id="birds"
  kind="bar"
  categories={["East", "West"]}
  series={[{ name: "Sightings", values: [32, 19] }]}
/>`,
  ],
  ThemeProvider: [
    "Scope a theme override to its children.",
    `<ThemeProvider value={{ colors: { primary: "#25634A" } }}>
  <Text id="label">Field notes</Text>
</ThemeProvider>`,
  ],
  Badge: [
    "Label a status in a word or two. Variants follow shadcn/ui: default, secondary, outline, success, warning and destructive.",
    `<Badge id="trend" variant="outline">+11%</Badge>`,
  ],
  Card: [
    "Group related content on a bordered surface. Compose it from CardHeader, CardContent and CardFooter.",
    `<Card id="revenue" style={{ width: 280 }}>
  <CardHeader id="revenue--header">
    <CardTitle id="revenue--title">Revenue</CardTitle>
    <CardDescription id="revenue--description">Q3, all stores</CardDescription>
  </CardHeader>
  <CardContent id="revenue--content">
    <Text id="revenue--value" role="display">$4.58M</Text>
  </CardContent>
  <CardFooter id="revenue--footer">
    <Badge id="revenue--trend" variant="secondary">+5.2%</Badge>
  </CardFooter>
</Card>`,
  ],
  CardContent: [
    "Hold a card's main content. It fills the space between header and footer, so footers line up across a row of cards.",
    `<CardContent id="revenue--content">
  <Text id="revenue--value" role="display">$4.58M</Text>
</CardContent>`,
  ],
  CardDescription: [
    "Add a muted line under a card title.",
    `<CardDescription id="revenue--description">Q3, all stores</CardDescription>`,
  ],
  CardFooter: [
    "Align badges and short notes along the bottom of a card.",
    `<CardFooter id="revenue--footer">
  <Badge id="revenue--trend" variant="secondary">+5.2%</Badge>
</CardFooter>`,
  ],
  CardHeader: [
    "Stack a card's title and description.",
    `<CardHeader id="revenue--header">
  <CardTitle id="revenue--title">Revenue</CardTitle>
</CardHeader>`,
  ],
  CardTitle: ["Name a card in editable heading text.", `<CardTitle id="revenue--title">Revenue</CardTitle>`],
  CodeBlock: [
    "Show a code excerpt on a slide.",
    `<CodeBlock id="command">
  pnpm exec pptx-ui preview survey.tsx
</CodeBlock>`,
  ],
  Flowchart: [
    "Draw a process as native shapes and connectors, laid out automatically.",
    `<Flowchart
  id="intake"
  nodes={[
    { id: "apply", label: "Apply online", shape: "pill" },
    { id: "check", label: "Eligible?", shape: "decision" },
    { id: "review", label: "Panel review", tone: "primary" },
    { id: "call", label: "Follow-up call" },
  ]}
  edges={[
    { from: "apply", to: "check" },
    { from: "check", to: "review", label: "yes" },
    { from: "check", to: "call", label: "unclear", dashed: true },
  ]}
/>`,
  ],
  FeatureRow: [
    "Pair a short marker with a title and supporting detail.",
    `<FeatureRow
  id="dusk"
  mark="A"
  title="Dusk count"
  detail="Meet by the bridge at sunset."
/>`,
  ],
  HeroSlide: [
    "Open a presentation with a title, eyebrow and short introduction.",
    `<HeroSlide
  id="cover"
  eyebrow="Field notes"
  title="The swifts are back"
  description="Six weeks of observations on the east bank."
/>`,
  ],
  Mark: ["Add the presentation mark at a chosen size.", `<Mark id="brand" size={32} tone="primary" />`],
  MetricCard: [
    "Pair a prominent value with its label and context.",
    `<MetricCard
  id="count"
  value="32"
  label="Swifts"
  detail="East bank at dusk"
/>`,
  ],
  MetricGridSlide: [
    "Compare a set of labeled metrics on one slide.",
    `<MetricGridSlide
  id="counts"
  eyebrow="Survey"
  title="Swifts by site"
  metrics={[
    { id: "east", value: "32", label: "East bank" },
    { id: "west", value: "19", label: "West bank" },
  ]}
/>`,
  ],
  Pill: [
    "Add a compact text label to a region.",
    `<Pill id="status" tone="success">
  Survey complete
</Pill>`,
  ],
  EvidenceGapContributionSlide: [
    "Summarize evidence and show how a proposed contribution addresses it.",
    `<EvidenceGapContributionSlide
  id="retention-evidence"
  title="Renewal interviews point to onboarding"
  evidence={[
    { badge: "18 calls", text: "Small teams needed help with initial setup." },
    { badge: "2 cohorts", text: "Guided setup reduced repeat support requests.", tone: "accent" },
  ]}
  contributionTitle="Guide customers through the first run"
  contribution="Show setup steps in the product and use the next cohort to check completion and renewal."
/>`,
  ],
  PipelineSlide: [
    "Describe the stages of a process in sequence.",
    `<PipelineSlide
  id="process"
  eyebrow="Method"
  title="From sighting to record"
  steps={[
    {
      number: 1,
      title: "Observe",
      description: "Count the birds at dusk.",
    },
    {
      number: 2,
      title: "Record",
      description: "Enter the total for each site.",
    },
  ]}
/>`,
  ],
  Separator: ["Draw a hairline rule in the theme's border color.", `<Separator id="divider" />`],
  SlideFooter: [
    "Place a source or page label at the foot of a slide.",
    `<SlideFooter id="footer" left="River survey" right="Spring 2026" />`,
  ],
  SlideHeader: [
    "Give a slide a consistent eyebrow, title and optional description.",
    `<SlideHeader
  id="heading"
  eyebrow="Results"
  title="More birds on the east bank"
/>`,
  ],
  StepCard: [
    "Explain one numbered action and its expected output.",
    `<StepCard
  id="observe"
  number={1}
  title="Observe"
  description="Count birds for ten minutes."
  output="One total per site"
/>`,
  ],
  Surface: [
    "Place content on a themed panel.",
    `<Surface id="summary" tone="muted">
  <Text id="summary-text">Six sites surveyed</Text>
</Surface>`,
  ],
  TextBlock: [
    "Set a text role on a reusable block of copy.",
    `<TextBlock id="method" role="body">
  We visited both banks at dusk.
</TextBlock>`,
  ],
  Tailwind: [
    "Compile static presentation-safe utility classes inside a deck subtree into typed styles.",
    `<Tailwind>
  <Box id="summary" className="bg-card rounded-lg p-6">
    <Text id="summary-text" className="text-card-ink">
      Six sites surveyed
    </Text>
  </Box>
</Tailwind>`,
  ],
};
