// TSX fragments imported from pptx-ui and checked when the docs build.
export const componentExamples: Record<string, readonly [string, string]> = {
  Funnel: [
    "Compare the number of people remaining at each stage. Bar widths use the first count as their common scale.",
    `<Funnel
  id="volunteers"
  stages={[
    { id: "invited", label: "Invited", value: 160 },
    { id: "registered", label: "Registered", value: 120 },
    { id: "trained", label: "Trained", value: 90 },
    { id: "active", label: "Active", value: 72 },
  ]}
/>`,
  ],
  WaterfallChart: [
    "Explain a change in a running total. Enter signed changes and the chart calculates the closing balance.",
    `<WaterfallChart
  id="participants"
  startLabel="April"
  start={72}
  changes={[
    { id: "joined", label: "Joined", value: 24 },
    { id: "left", label: "Left", value: -9 },
    { id: "returned", label: "Returned", value: 5 },
  ]}
  endLabel="May"
/>`,
  ],
  OrgChart: [
    "Show a team structure. Give each person a stable ID and use reportsTo for their manager's ID.",
    `<OrgChart id="field-team" people={[
  { id: "maya", name: "Maya Chen", role: "Survey director" },
  { id: "sam", name: "Sam Patel", role: "Field operations", reportsTo: "maya" },
  { id: "ida", name: "Ida Lee", role: "Research", reportsTo: "maya" },
  { id: "alex", name: "Alex Kim", role: "Partnerships", reportsTo: "maya" },
]} />`,
  ],
  Timeline: [
    "Show milestones in order. Use a milestone ID to mark the current step.",
    `<Timeline
  id="field-season"
  current="count"
  items={[
    { id: "train", date: "March", title: "Train volunteers", description: "Practice identifying calls at dusk." },
    { id: "count", date: "April", title: "Count the first arrivals", description: "Visit both banks every Friday." },
    { id: "report", date: "June", title: "Publish the survey", description: "Share the counts with each site lead." },
  ]}
/>`,
  ],
  Roadmap: [
    "Group work into phases. Highlight a phase by its ID, even when the phases change order.",
    `<Roadmap
  id="survey-plan"
  current="now"
  phases={[
    { id: "now", title: "Now", items: ["Choose six sites", "Recruit local guides"] },
    { id: "next", title: "Next", items: ["Run the first survey", "Check unusual counts"] },
    { id: "later", title: "Later", items: ["Map migration routes", "Publish field notes"] },
  ]}
/>`,
  ],
  ComparisonTable: [
    "Compare options in one editable PowerPoint table. Name a column to emphasize its values.",
    `<ComparisonTable
  id="field-sites"
  columns={["East bank", "West bank"]}
  highlight="East bank"
  rowHeader="Site feature"
  rows={[
    { label: "View", values: ["Open water", "Tall reeds"] },
    { label: "Walk from town", values: ["15 minutes", "5 minutes"] },
    { label: "Peak count", values: ["32 birds", "18 birds"] },
  ]}
/>`,
  ],
  Gantt: [
    "Draw a schedule with editable bars. Each task includes its start and end periods.",
    `<Gantt
  id="fieldwork"
  periods={["Mar", "Apr", "May", "Jun", "Jul", "Aug"]}
  tasks={[
    { id: "training", label: "Training", start: "Mar", end: "Apr" },
    { id: "surveys", label: "River surveys", start: "Apr", end: "Jun" },
    { id: "review", label: "Data review", start: "Jun", end: "Jul" },
    { id: "publication", label: "Publication", start: "Aug", end: "Aug" },
  ]}
/>`,
  ],
  Kpi: [
    "Show a metric, its percentage change and a small trend line. Supply the oldest observation first.",
    `<Kpi
  id="survey-count"
  label="Swifts per evening"
  value="12.4"
  delta={23.5}
  trend={[4, 6, 8, 9, 12.4]}
/>`,
  ],
  ProgressBar: [
    "Show a completed share with a native fill and an editable percentage.",
    `<ProgressBar id="sites" label="Sites surveyed" value={9} max={12} />`,
  ],
  Callout: [
    "Draw attention to a short message with a matching icon and heading.",
    `<Callout id="change" title="New meeting point" tone="warning">
  Meet at the <Strong>east bank</Strong> while the bridge is closed.
</Callout>`,
  ],
  Icon: [
    "Pair a label with an editable symbol. Size is measured in points.",
    `<Row id="count-change" style={{ alignItems: "center", gap: 10 }}>
  <Icon id="rise" name="arrow-up-right" size={32} />
  <Text id="change-label">Four more sightings than last week</Text>
</Row>`,
  ],
  Footnote: [
    "Credit a source or qualify a result with a short editable note.",
    `<Footnote id="method">
  Counts include ten minutes of observation per site, starting at dusk.
</Footnote>`,
  ],
  Split: [
    "Divide the available width between two children after reserving the gap. Wrap several items on one side in a Column.",
    `<Split id="survey" ratio="40:60" gap={32}>
  <Heading id="finding">Swifts returned early</Heading>
  <Paragraph id="details">
    We saw the first pair on 8 April, two weeks earlier than last spring.
  </Paragraph>
</Split>`,
  ],
  Center: [
    "Center a group on both axes. Leave its size open to use the available space.",
    `<Center id="cover" style={{ gap: 12 }}>
  <Eyebrow id="season">Spring survey</Eyebrow>
  <Text id="title" role="title">Back at the bridge</Text>
</Center>`,
  ],
  Spacer: [
    "Push a sibling to the far edge of a row or column. Supply size for a fixed distance in points.",
    `<Row id="folio" style={{ alignItems: "center" }}>
  <Heading id="site">East bank</Heading>
  <Spacer id="between" />
  <Eyebrow id="date">8 April</Eyebrow>
</Row>`,
  ],
  Inset: [
    "Add padding inside a region. Use a pair of values for vertical and horizontal space.",
    `<Inset id="note" padding={[24, 36]} style={{ backgroundColor: "#E7F2EE" }}>
  <Paragraph id="meeting">Meet on the west bank ten minutes before dusk.</Paragraph>
</Inset>`,
  ],
  Cluster: [
    "Keep related items on a single row with a shared gap and vertically aligned centers.",
    `<Cluster id="legend" gap={10}>
  <Shape id="swift-marker" kind="ellipse" fill="#176B68" style={{ width: 14, height: 14 }} />
  <Paragraph id="species">Common swift</Paragraph>
</Cluster>`,
  ],
  AspectRatio: [
    "Set a frame’s width in points and derive its height from the ratio. The default ratio is 16:9.",
    `<AspectRatio id="plate" width={400} ratio="4:3" style={{ backgroundColor: "#173A42" }}>
  <Center id="caption">
    <Heading id="place" style={{ color: "#FFFFFF" }}>East bank</Heading>
  </Center>
</AspectRatio>`,
  ],
  Eyebrow: [
    "Introduce a headline with a short line in the theme’s label style.",
    `<Column id="cover" style={{ gap: 8 }}>
  <Eyebrow id="section">River survey</Eyebrow>
  <Text id="headline" role="title">The first swifts of spring</Text>
</Column>`,
  ],
  Heading: [
    "Give a section an editable heading. Use Text with the title role for a slide title.",
    `<Heading id="site">Early arrivals at the footbridge</Heading>`,
  ],
  Paragraph: [
    "Write editable body copy with the theme’s font and spacing. Use inline emphasis for key figures.",
    `<Paragraph id="result">
  We counted <Strong>32 swifts</Strong> in ten minutes.
</Paragraph>`,
  ],
  Deck: [
    "Set the title and canvas for a presentation.",
    `<Deck id="survey" title="Spring survey" layout="wide">
  <Slide id="cover" title="Cover" />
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
  Span: [
    "Change the color of a phrase inside an editable text box.",
    `<Text id="count" role="title">
  We counted <Span style={{ color: "#176B68" }}>32 swifts</Span> at dusk.
</Text>`,
  ],
  Strong: [
    "Emphasize a phrase in bold without splitting the text box.",
    `<Text id="arrival">Swifts arrived <Strong>two weeks earlier</Strong> this spring.</Text>`,
  ],
  Em: [
    "Italicize part of a sentence, such as a species name.",
    `<Text id="species">Common swift (<Em>Apus apus</Em>)</Text>`,
  ],
  Link: [
    "Add a clickable web or email link inside a text box.",
    `<Text id="report">Read the <Link href="https://example.com/survey">survey notes</Link>.</Text>`,
  ],
  List: [
    "Keep numbered steps together in one native PowerPoint text box.",
    `<List id="instructions" ordered>
  <ListItem>Choose a spot beside the river.</ListItem>
  <ListItem>Count for ten minutes at dusk.</ListItem>
  <ListItem>Record the highest count.</ListItem>
</List>`,
  ],
  ListItem: [
    "Nest a supporting detail under a list item with level.",
    `<List id="sites">
  <ListItem>East bank</ListItem>
  <ListItem level={1}>Meet by the footbridge at dusk.</ListItem>
  <ListItem>West bank</ListItem>
</List>`,
  ],
  TitleSlide: [
    "Open a deck with a headline and a byline.",
    `<TitleSlide
  id="cover"
  eyebrow="RIVER SURVEY"
  title="Swifts returned two weeks earlier"
  byline="Field team · May 2026"
/>`,
  ],
  AgendaSlide: [
    "Highlight the current topic on a numbered agenda.",
    `<AgendaSlide
  id="agenda"
  items={["Survey sites", "First arrivals", "Next count"]}
  current={1}
/>`,
  ],
  SectionSlide: [
    "Introduce the next section with a number and a short description.",
    `<SectionSlide
  id="arrivals"
  number="02"
  title="First arrivals"
  description="When the first swifts reached each bank."
/>`,
  ],
  BulletsSlide: [
    "Summarize the main findings in a short list.",
    `<BulletsSlide
  id="findings"
  title="Swifts arrived earlier on both banks"
  items={["First sighting on 8 April", "Both sites active by 12 April", "Peak count of 32 birds"]}
/>`,
  ],
  ComparisonSlide: [
    "Compare two options and close with a recommendation.",
    `<ComparisonSlide
  id="sites"
  title="Where should we count next?"
  left={{ title: "East bank", items: ["Open view", "Access by footbridge"] }}
  right={{ title: "West bank", items: ["Dense reeds", "Short walk from town"] }}
  verdict="Start on the east bank for the clearest view."
/>`,
  ],
  TwoColumnSlide: [
    "Put editable content side by side under separate headings.",
    `<TwoColumnSlide
  id="counts"
  title="Dusk counts by site"
  leftHeading="East bank"
  left={<Text id="east">32 birds at the bridge</Text>}
  rightHeading="West bank"
  right={<Text id="west">18 birds above the reeds</Text>}
/>`,
  ],
  ImageTextSlide: [
    "Pair a photograph with observations and describe the image for screen readers.",
    `<ImageTextSlide
  id="river"
  title="A clear view from the footbridge"
  image={{ src: "./river.jpg", alt: "Sand martins above the river", fit: "cover" }}
  body={["Face upstream at dusk", "Watch the open water above the bend"]}
/>`,
  ],
  QuoteSlide: [
    "Give one quotation the slide and credit its speaker.",
    `<QuoteSlide
  id="field-note"
  quote="We heard them over the bridge before we saw the first bird."
  author="Jo Silva"
  role="East bank volunteer"
/>`,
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
    {
      number: 3,
      title: "Compare",
      description: "Set each site against last spring.",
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
    <Text id="summary-text" className="text-card-foreground">
      Six sites surveyed
    </Text>
  </Box>
</Tailwind>`,
  ],
};

/** Nodes an example refers to but does not contain, drawn beside it in the preview. */
const previewContext: Record<string, string> = {
  Connector: `<Row id="seasons" style={{ gap: 240, justifyContent: "center", alignItems: "center", allowOverlap: true }}>
  <Box id="winter" style={{ padding: 16, backgroundColor: "E7EEF5", borderRadius: 8 }}><Text id="winter-label">Winter grounds</Text></Box>
  <Box id="summer" style={{ padding: 16, backgroundColor: "E7EEF5", borderRadius: 8 }}><Text id="summer-label">Summer grounds</Text></Box>
</Row>`,
};

/** A fragment becomes a whole deck: decks as is, slides inside a deck, everything else on a slide. */
export function exampleDeckSource(fragment: string, name = ""): string {
  const context = previewContext[name] ?? "";
  const indent = (source: string) => source.replace(/^./gmu, "  $&");
  const trimmed = `${context}\n${fragment.trim()}`.trim();
  let body = trimmed;
  if (!trimmed.startsWith("<Deck")) {
    if (!/^<(?:Slide|\w+Slide)\b/u.test(trimmed)) {
      const note = trimmed.startsWith("<Notes")
        ? '<Text id="preview-note" role="caption">Notes appear in the presenter view.</Text>\n'
        : "";
      body = `<Slide id="preview" title="${name || "Component"} example" style={{ padding: 48, justifyContent: "center" }}>\n${indent(note + trimmed)}\n</Slide>`;
    }
    body = `<Deck id="example" layout="wide">\n${indent(body)}\n</Deck>`;
  }
  const tags = [...body.matchAll(/<([A-Z]\w*)/gu)].map((match) => match[1]!);
  const imports = [...new Set(tags)].join(", ");
  const asset = body.includes('"./river.jpg"') ? "// Place river.jpg beside this file or change the image path.\n" : "";
  return `${asset}import { ${imports} } from "pptx-ui";\n\nexport default (\n${indent(body)}\n);\n`;
}
