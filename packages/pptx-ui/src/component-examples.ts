// TSX fragments imported from pptx-ui and checked when the docs build.
export const componentExamples: Record<string, readonly [string, string]> = {
  Funnel: [
    "Compare the number of people remaining at each stage. Bar widths use the first count as their common scale.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">72 of 160 volunteers joined the count</Text>
  <Funnel
    id="volunteers"
    stages={[
      { id: "invited", label: "Invited", value: 160 },
      { id: "registered", label: "Registered", value: 120 },
      { id: "trained", label: "Trained", value: 90 },
      { id: "active", label: "Active", value: 72 },
    ]}
  />
</Column>`,
  ],
  WaterfallChart: [
    "Explain a change in a running total. Enter signed changes and the chart calculates the closing balance.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">The team grew by 20 volunteers</Text>
  <WaterfallChart
    id="participants"
    startLabel="April"
    start={72}
    changes={[
      { id: "joined", label: "Joined", value: 24 },
      { id: "left", label: "Left", value: -9 },
      { id: "returned", label: "Returned", value: 5 },
    ]}
    endLabel="May"
  />
</Column>`,
  ],
  OrgChart: [
    "Show a team structure. Give each person a stable ID and use reportsTo for their manager's ID.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Who leads the spring survey?</Text>
  <OrgChart id="field-team" people={[
    { id: "maya", name: "Maya Chen", role: "Survey director" },
    { id: "sam", name: "Sam Patel", role: "Field operations", reportsTo: "maya" },
    { id: "ida", name: "Ida Lee", role: "Research", reportsTo: "maya" },
    { id: "alex", name: "Alex Kim", role: "Partnerships", reportsTo: "maya" },
  ]} />
</Column>`,
  ],
  Timeline: [
    "Show milestones in order. Use a milestone ID to mark the current step.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">The first three months in the field</Text>
  <Timeline
    id="field-season"
    current="count"
    items={[
      { id: "train", date: "March", title: "Train volunteers", description: "Practice identifying calls at dusk." },
      { id: "count", date: "April", title: "Count the first arrivals", description: "Visit both banks every Friday." },
      { id: "report", date: "June", title: "Publish the survey", description: "Share the counts with each site lead." },
    ]}
  />
</Column>`,
  ],
  Roadmap: [
    "Group work into phases. Highlight a phase by its ID, even when the phases change order.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">From field notes to a migration map</Text>
  <Roadmap
    id="survey-plan"
    current="now"
    phases={[
      { id: "now", title: "Now", items: ["Choose six sites", "Recruit local guides"] },
      { id: "next", title: "Next", items: ["Run the first survey", "Check unusual counts"] },
      { id: "later", title: "Later", items: ["Map migration routes", "Publish field notes"] },
    ]}
  />
</Column>`,
  ],
  ComparisonTable: [
    "Compare options in one editable PowerPoint table. Name a column to emphasize its values.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">The east bank offers the clearest view</Text>
  <ComparisonTable
    id="field-sites"
    columns={["East bank", "West bank"]}
    highlight="East bank"
    rowHeader="Site feature"
    rows={[
      { label: "View", values: ["Open water", "Tall reeds"] },
      { label: "Walk from town", values: ["15 minutes", "5 minutes"] },
      { label: "Peak count", values: ["32 birds", "18 birds"] },
    ]}
  />
</Column>`,
  ],
  Gantt: [
    "Draw a schedule with editable bars. Each task includes its start and end periods.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">River survey schedule</Text>
  <Gantt
    id="fieldwork"
    periods={["Mar", "Apr", "May", "Jun", "Jul", "Aug"]}
    tasks={[
      { id: "training", label: "Training", start: "Mar", end: "Apr" },
      { id: "surveys", label: "River surveys", start: "Apr", end: "Jun" },
      { id: "review", label: "Data review", start: "Jun", end: "Jul" },
      { id: "publication", label: "Publication", start: "Aug", end: "Aug" },
    ]}
  />
</Column>`,
  ],
  Kpi: [
    "Show a metric, its percentage change and a small trend line. Supply the oldest observation first.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Six evenings on the river</Text>
  <Row id="summary" style={{ gap: 24 }}>
    <Kpi id="east" label="East bank" value="32" delta={28}
      trend={[25, 22, 26, 29, 28, 32]}
      style={{ flexGrow: 1, padding: 28, backgroundColor: "#CEF0DD" }} />
    <Kpi id="west" label="West bank" value="19" delta={-5}
      trend={[20, 21, 19, 18, 21, 19]}
      style={{ flexGrow: 1, padding: 28, backgroundColor: "#FFE3CA" }} />
  </Row>
</Column>`,
  ],
  ProgressBar: [
    "Show a completed share with a native fill and an editable percentage.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Survey coverage</Text>
  <ProgressBar id="north" label="North bank" value={12} max={12} />
  <ProgressBar id="west" label="West bank" value={9} max={12} />
  <ProgressBar id="south" label="South bank" value={4} max={12} />
</Column>`,
  ],
  Callout: [
    "Draw attention to a short message with a matching icon and heading.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Saturday’s river walk</Text>
  <Callout id="change" title="New meeting point" tone="warning">
    Meet at the <Strong>east bank</Strong> while the bridge is closed.
  </Callout>
  <Callout id="kit" title="What to bring" tone="info">
    Pack binoculars and a pencil. We supply the count sheets.
  </Callout>
</Column>`,
  ],
  Icon: [
    "Pair a label with an editable symbol. Size is measured in points.",
    `<Row id="change" style={{ padding: 44, gap: 24, alignItems: "center", backgroundColor: "#D8F2DB" }}>
  <Icon id="rise" name="arrow-up-right" size={88} />
  <Column id="result" style={{ gap: 6 }}>
    <Text id="increase" role="display">+28%</Text>
    <Paragraph id="meaning">More swifts than last week at the east bank</Paragraph>
  </Column>
</Row>`,
  ],
  Footnote: [
    "Credit a source or qualify a result with a short editable note.",
    `<Column id="result" style={{ gap: 20 }}>
  <Eyebrow id="period">River survey · April</Eyebrow>
  <Text id="count" role="display">51 swifts at dusk</Text>
  <Separator id="rule" />
  <Footnote id="method">Two teams counted simultaneously for ten minutes, one on each bank.</Footnote>
</Column>`,
  ],
  Split: [
    "Divide the available width between two children after reserving the gap. Wrap several items on one side in a Column.",
    `<Split id="survey" ratio="40:60" gap={24}>
  <Box id="date" style={{ backgroundColor: "#243764", padding: 42 }}>
    <Text id="day" role="display" style={{ color: "#FFFFFF" }}>8 April</Text>
  </Box>
  <Column id="story" style={{ gap: 12, padding: 22 }}>
    <Heading id="finding">Swifts returned early</Heading>
    <Paragraph id="details">We saw the first pair two weeks earlier than last spring.</Paragraph>
  </Column>
</Split>`,
  ],
  Center: [
    "Center a group on both axes. Leave its size open to use the available space.",
    `<Center id="cover" style={{ gap: 16, backgroundColor: "#182546" }}>
  <Mark id="logo" size={60} tone="light" />
  <Text id="title" role="display" style={{ color: "#FFFFFF" }}>Back at the bridge</Text>
</Center>`,
  ],
  Spacer: [
    "Push a sibling to the far edge of a row or column. Supply size for a fixed distance in points.",
    `<Row id="folio" style={{ padding: 32, alignItems: "center", backgroundColor: "#DEDFFF" }}>
  <Heading id="site">East bank</Heading>
  <Spacer id="between" />
  <Badge id="status" variant="success">Survey complete</Badge>
</Row>`,
  ],
  Inset: [
    "Add padding inside a region. Use a pair of values for vertical and horizontal space.",
    `<Inset id="note" padding={[48, 60]} style={{ backgroundColor: "#FFDEB9", borderRadius: 20 }}>
  <Column id="meeting" style={{ gap: 16 }}>
    <Eyebrow id="time" style={{ color: "#623018" }}>Saturday · 18:30</Eyebrow>
    <Text id="place" role="title">Meet at the old mill.</Text>
    <Paragraph id="route">Take the path along the west bank to the wooden gate.</Paragraph>
  </Column>
</Inset>`,
  ],
  Cluster: [
    "Keep related items on a single row with a shared gap and vertically aligned centers.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Birds along the river</Text>
  <Cluster id="legend" gap={16}>
    <Shape id="swift-marker" kind="ellipse" fill="#4453B7" style={{ width: 24, height: 24 }} />
    <Heading id="swifts">Swifts</Heading>
    <Shape id="martin-marker" kind="ellipse" fill="#ED724F" style={{ width: 24, height: 24 }} />
    <Heading id="martins">Sand martins</Heading>
  </Cluster>
</Column>`,
  ],
  AspectRatio: [
    "Set a frame’s width in points and derive its height from the ratio. The default ratio is 16:9.",
    `<Row id="frames" style={{ gap: 24, alignItems: "center" }}>
  <AspectRatio id="standard" width={400} ratio="4:3" style={{ backgroundColor: "#173A42" }}>
    <Center id="standard-label">
      <Text id="standard-size" role="title" style={{ color: "#FFFFFF" }}>4:3</Text>
    </Center>
  </AspectRatio>
  <AspectRatio id="wide" width={400} ratio="16:9" style={{ backgroundColor: "#BDEADB" }}>
    <Center id="wide-label"><Text id="wide-size" role="title">16:9</Text></Center>
  </AspectRatio>
</Row>`,
  ],
  Eyebrow: [
    "Introduce a headline with a short line in the theme’s label style.",
    `<Column id="cover" style={{ gap: 14, padding: 48, backgroundColor: "#D7EAE2" }}>
  <Eyebrow id="section" style={{ color: "#174C40" }}>Field notes   /   No. 04</Eyebrow>
  <Text id="headline" role="display">The first swifts of spring</Text>
</Column>`,
  ],
  Heading: [
    "Give a section an editable heading. Use Text with the title role for a slide title.",
    `<Column id="brief" style={{ gap: 16 }}>
  <Heading id="site" style={{ fontSize: 40 }}>Early arrivals at the footbridge</Heading>
  <Paragraph id="detail">On 8 April, a pair of swifts circled the mill before sunset.</Paragraph>
</Column>`,
  ],
  Paragraph: [
    "Write editable body copy with the theme’s font and spacing. Use inline emphasis for key figures.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">The evening count</Text>
  <Paragraph id="result" style={{ fontSize: 26 }}>
    We counted <Strong>32 swifts</Strong> over the east bank in ten minutes.
    Most flew low over the water where the river bends.
  </Paragraph>
</Column>`,
  ],
  Deck: [
    "Set the title and canvas for a presentation.",
    `<Deck id="survey" title="Spring survey" layout="wide">
  <HeroSlide id="cover" eyebrow="River watch" title="Spring survey"
    description="Six weeks on the river, from first arrivals to peak counts." />
  <AgendaSlide id="plan" items={["Survey sites", "First arrivals", "Peak counts"]} />
</Deck>`,
  ],
  Slide: [
    "Start a new PowerPoint slide and set its content margins.",
    `<Slide id="cover" background="#222954" style={{ padding: 64, justifyContent: "center", gap: 20 }}>
  <Shape id="sun" kind="ellipse" fill="#FFAB72" style={{ width: 92, height: 92 }} />
  <Text id="title" role="display" style={{ color: "#FFFFFF" }}>Spring survey</Text>
  <Text id="subtitle" style={{ color: "#C5D4FF" }}>River watch · April to June</Text>
</Slide>`,
  ],
  Text: [
    "Add editable text. Choose a role for its typography and keep an ID for later edits.",
    `<Column id="result" style={{ gap: 16 }}>
  <Text id="date" role="label">EAST BANK   /   8 APRIL</Text>
  <Text id="finding" role="display">Two weeks early.</Text>
  <Text id="detail" role="body">The first pair crossed the footbridge just before sunset.</Text>
</Column>`,
  ],
  Span: [
    "Change the color of a phrase inside an editable text box.",
    `<Text id="count" role="display" style={{ fontSize: 54 }}>
  We counted <Span style={{ color: "#434DC2" }}>32 swifts</Span> at dusk.
</Text>`,
  ],
  Strong: [
    "Emphasize a phrase in bold without splitting the text box.",
    `<Text id="arrival" style={{ fontSize: 38, lineHeight: 1.25 }}>
  Swifts arrived <Strong>two weeks earlier</Strong> this spring than last year.
</Text>`,
  ],
  Em: [
    "Italicize part of a sentence, such as a species name.",
    `<Column id="species" style={{ gap: 12 }}>
  <Text id="common" role="display">Common swift</Text>
  <Text id="latin" style={{ fontSize: 32, color: "#36479C" }}><Em>Apus apus</Em></Text>
</Column>`,
  ],
  Link: [
    "Add a clickable web or email link inside a text box.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Try another presentation</Text>
  <Text id="report" style={{ fontSize: 26 }}>
    Open the <Link href="https://pptx-ui.vercel.app/#gallery">template gallery</Link> to download a complete deck.
  </Text>
</Column>`,
  ],
  List: [
    "Keep numbered steps together in one native PowerPoint text box.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">How to count swifts</Text>
  <List id="instructions" ordered>
    <ListItem>Choose a spot beside the river.</ListItem>
    <ListItem>Count for ten minutes at dusk.</ListItem>
    <ListItem>Record the highest count.</ListItem>
  </List>
</Column>`,
  ],
  ListItem: [
    "Nest a supporting detail under a list item with level.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Where to meet</Text>
  <List id="sites">
    <ListItem>East bank</ListItem>
    <ListItem level={1}>Meet by the footbridge at dusk.</ListItem>
    <ListItem>West bank</ListItem>
    <ListItem level={1}>Take the towpath to the mill gate.</ListItem>
  </List>
</Column>`,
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
  title="Swifts at dusk"
  description="Both teams counted for ten minutes on 8 April."
  leftHeading="East bank"
  left={<MetricCard id="east" value="32" label="Swifts" detail="Above the bridge" />}
  rightHeading="West bank"
  right={<MetricCard id="west" tone="accent" value="19" label="Swifts" detail="Over the reeds" />}
/>`,
  ],
  ImageTextSlide: [
    "Pair a photograph with observations and describe the image for screen readers.",
    `<ImageTextSlide
  id="river"
  title="A clear view from the footbridge"
  image={{ src: "./swifts.jpg", alt: "Swifts flying over a river at sunset", fit: "cover" }}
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
    `<Box id="inset" style={{ padding: 48, backgroundColor: "#DDE0FF", borderRadius: 20 }}>
  <Text id="quote" role="title">We heard the first calls before we saw a single bird.</Text>
</Box>`,
  ],
  Column: [
    "Arrange children from top to bottom with a gap in points.",
    `<Column id="entry" style={{ gap: 18, padding: 42, backgroundColor: "#DDF1DD" }}>
  <Eyebrow id="date" style={{ color: "#174C40" }}>Field notes · 08 April</Eyebrow>
  <Text id="site" role="display">East bank</Text>
  <Text id="detail">32 swifts feeding above the footbridge at dusk.</Text>
</Column>`,
  ],
  Row: [
    "Arrange children from left to right. Use alignItems to set their vertical alignment.",
    `<Row id="banks" style={{ gap: 24, alignItems: "center" }}>
  <Box id="east" style={{ flexGrow: 1, flexBasis: 0, padding: 40, backgroundColor: "#BDEADB" }}>
    <Text id="east-label" role="title">East bank</Text>
  </Box>
  <Box id="west" style={{ flexGrow: 1, flexBasis: 0, padding: 40, backgroundColor: "#FFD4BA" }}>
    <Text id="west-label" role="title">West bank</Text>
  </Box>
</Row>`,
  ],
  Stack: [
    "Create a positioning context for intentional overlays.",
    `<Stack id="poster" style={{ height: 340, backgroundColor: "#242C62", allowOverlap: true }}>
  <Shape id="sun" kind="ellipse" fill="#FFA16B"
    style={{ position: "absolute", left: 528, top: 40, width: 260, height: 260 }} />
  <Box id="horizon" style={{ position: "absolute", top: 206, left: 0, width: 864, height: 134, backgroundColor: "#4655BC" }} />
  <Text id="time" role="display" style={{ width: 420, margin: 48, color: "#FFFFFF" }}>After dusk</Text>
</Stack>`,
  ],
  Grid: [
    "Arrange sites in two equal columns. Grid fills each row from left to right. Use columnGap and rowGap to control the space between cards.",
    `<Column id="survey" style={{ gap: 24 }}>
  <Text id="heading" role="title">Swifts at dusk</Text>
  <Grid id="sites" columns={2} columnGap={16} rowGap={16}>
    {[
      { id: "north", site: "North bank", count: 84, fill: "#D7D6FF" },
      { id: "bridge", site: "Old bridge", count: 62, fill: "#BDEADB" },
      { id: "mill", site: "Mill pond", count: 48, fill: "#FFD4BA" },
      { id: "south", site: "South bank", count: 36, fill: "#FFE89B" },
    ].map(({ id, site, count, fill }) => (
      <Column key={id} id={id}
        style={{ backgroundColor: fill, padding: 24, gap: 14, borderRadius: 14 }}>
        <Text id={id + "-site"} style={{ fontSize: 20 }}>{site}</Text>
        <Text id={id + "-count"} style={{ fontSize: 48, fontWeight: 700 }}>{count}</Text>
        <Box id={id + "-bar"} style={{ width: count * 4, height: 8, backgroundColor: "#22233E" }} />
      </Column>
    ))}
  </Grid>
</Column>`,
  ],
  Group: [
    "Group related nodes into one layout region. Each child exports as a separate PowerPoint object.",
    `<Group id="site" style={{ gap: 12, padding: 36, backgroundColor: "#D4EAF8" }}>
  <Text id="location" role="title">Old bridge</Text>
  <Text id="count" role="display">62 swifts</Text>
  <Text id="time">Friday · 18:30 to 18:40</Text>
</Group>`,
  ],
  Shape: [
    "Draw a native editable shape.",
    `<Row id="palette" style={{ gap: 28, justifyContent: "center", alignItems: "center" }}>
  <Shape id="sun" kind="ellipse" fill="#FF754E" style={{ width: 204, height: 204 }} />
  <Shape id="hill" kind="roundRect" fill="#303FC2" style={{ width: 204, height: 204, borderRadius: 42 }} />
  <Shape id="field" kind="rect" fill="#B6D657" style={{ width: 204, height: 204 }} />
</Row>`,
  ],
  Line: [
    "Draw a line with an editable stroke.",
    `<Column id="section" style={{ gap: 20 }}>
  <Line id="rule" color="#414CC0" width={8} style={{ width: 148 }} />
  <Text id="title" role="display">First arrivals</Text>
  <Paragraph id="detail">April observations from both sides of the river</Paragraph>
</Column>`,
  ],
  Connector: [
    "Join two nodes by ID. Sides are picked automatically, the line stops short of each node, and bends are rounded.",
    `<Slide id="route" style={{ padding: 48, gap: 60, justifyContent: "center" }}>
  <Text id="heading" role="title">The spring migration</Text>
  <Row id="seasons" style={{ gap: 224, justifyContent: "center" }}>
    <Box id="winter" style={{ padding: 32, backgroundColor: "#D7DEFD", borderRadius: 14 }}>
      <Heading id="winter-label">Winter grounds</Heading>
    </Box>
    <Box id="summer" style={{ padding: 32, backgroundColor: "#FFDBAD", borderRadius: 14 }}>
      <Heading id="summer-label">Summer grounds</Heading>
    </Box>
  </Row>
  <Connector id="migration" from={{ node: "winter" }} to={{ node: "summer" }} label="April" />
</Slide>`,
  ],
  Image: [
    "Place a local image with an accessible description and a defined size.",
    `<Row id="field-note" style={{ alignItems: "center", gap: 40 }}>
  <Image id="flight" src="./swifts.jpg" alt="Swifts flying over a river at sunset"
    fit="cover" style={{ width: 424, height: 424 }} />
  <Column id="caption" style={{ gap: 16, flexGrow: 1, flexBasis: 0 }}>
    <Eyebrow id="location">Field notes · East bank</Eyebrow>
    <Text id="title" role="title">The last light on the river</Text>
    <Paragraph id="detail">Watch for the long, curved wings of swifts above the water.</Paragraph>
  </Column>
</Row>`,
  ],
  Notes: [
    "Add speaker notes to a slide.",
    `<Slide id="question" background="#243248" style={{ padding: 72, justifyContent: "center" }}>
  <Text id="prompt" role="display" style={{ color: "#FFFFFF" }}>Where did you see your first swift?</Text>
  <Notes>Give everyone a moment to think, then invite two people to share their sightings.</Notes>
</Slide>`,
  ],
  Table: [
    "Export rows and columns as editable PowerPoint cells.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Swifts counted at dusk</Text>
  <Table id="counts" header
    columns={[{ header: "Site" }, { header: "April" }, { header: "May" }]}
    rows={[
      ["North bank", "70", "84"],
      ["Old bridge", "54", "62"],
      ["Mill pond", "41", "48"],
      ["South bank", "29", "36"],
    ]}
  />
</Column>`,
  ],
  Chart: [
    "Plot categories and series with editable data.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">More swifts at every site in May</Text>
  <Chart id="birds" kind="bar" showLegend
    categories={["North bank", "Old bridge", "Mill pond", "South bank"]}
    series={[
      { name: "April", values: [70, 54, 41, 29], color: "#ACB6E7" },
      { name: "May", values: [84, 62, 48, 36], color: "#3548BB" },
    ]}
    style={{ height: 310 }}
  />
</Column>`,
  ],
  ThemeProvider: [
    "Scope a theme override to its children.",
    `<Row id="reports" style={{ gap: 24 }}>
  <Card id="default" style={{ width: 420 }}>
    <CardTitle id="day">Day survey</CardTitle>
    <CardDescription id="day-time">Meet at the old bridge at noon.</CardDescription>
  </Card>
  <ThemeProvider value={{ colors: { card: "#242C62", cardForeground: "#FFFFFF", mutedForeground: "#DCDEFF" } }}>
    <Card id="night" style={{ width: 420 }}>
      <CardTitle id="dusk">Dusk survey</CardTitle>
      <CardDescription id="night-time">Meet by the river at sunset.</CardDescription>
    </Card>
  </ThemeProvider>
</Row>`,
  ],
  Badge: [
    "Label a status in a word or two. Variants follow shadcn/ui: default, secondary, outline, success, warning and destructive.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Survey status</Text>
  <Row id="sites" style={{ gap: 14 }}>
    <Badge id="east" variant="success">East bank · Complete</Badge>
    <Badge id="west" variant="warning">West bank · Delayed</Badge>
    <Badge id="mill" variant="outline">Mill pond · Planned</Badge>
  </Row>
</Column>`,
  ],
  Card: [
    "Group related content on a bordered surface. Compose it from CardHeader, CardContent and CardFooter.",
    `<Center id="frame">
  <Card id="revenue" style={{ width: 420 }}>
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
  </Card>
</Center>`,
  ],
  CardContent: [
    "Hold a card's main content. It fills the space between header and footer, so footers line up across a row of cards.",
    `<Center id="frame">
  <Card id="summary" variant="default" style={{ width: 460, padding: 32 }}>
    <CardTitle id="title">Quarterly revenue</CardTitle>
    <CardContent id="revenue" style={{ flexGrow: 0 }}>
      <Text id="value" role="display">$4.58M</Text>
      <ProgressBar id="progress" label="Annual target" value={4.58} max={6} />
    </CardContent>
  </Card>
</Center>`,
  ],
  CardDescription: [
    "Add a muted line under a card title.",
    `<Center id="frame">
  <Card id="summary" variant="default" style={{ width: 460, padding: 32 }}>
    <CardTitle id="title">Repeat customers</CardTitle>
    <CardDescription id="scope">Customers with two or more orders in the past 90 days</CardDescription>
    <Text id="count" role="display">1,284</Text>
  </Card>
</Center>`,
  ],
  CardFooter: [
    "Align badges and short notes along the bottom of a card.",
    `<Center id="frame">
  <Card id="summary" variant="default" style={{ width: 460, padding: 32 }}>
    <CardTitle id="title">Online orders</CardTitle>
    <Text id="orders" role="display">8,420</Text>
    <Separator id="rule" />
    <CardFooter id="comparison">
      <Badge id="growth" variant="success">+12%</Badge>
      <CardDescription id="period">Since last quarter</CardDescription>
    </CardFooter>
  </Card>
</Center>`,
  ],
  CardHeader: [
    "Stack a card's title and description.",
    `<Center id="frame">
  <Card id="summary" variant="muted" style={{ width: 460, padding: 32 }}>
    <CardHeader id="intro">
      <CardTitle id="title">Spring fieldwork</CardTitle>
      <CardDescription id="scope">Visits completed across the river valley</CardDescription>
    </CardHeader>
    <ProgressBar id="progress" label="Survey days" value={18} max={24} />
  </Card>
</Center>`,
  ],
  CardTitle: [
    "Name a card in editable heading text.",
    `<Center id="frame">
  <Card id="summary" variant="inverted" style={{ width: 460, padding: 32 }}>
    <CardTitle id="title" style={{ fontSize: 34 }}>The evening count</CardTitle>
    <CardDescription id="when">Thursday · East bank · 18:30</CardDescription>
  </Card>
</Center>`,
  ],
  CodeBlock: [
    "Show a code excerpt on a slide.",
    `<Column id="commands" style={{ gap: 16 }}>
  <Text id="heading" role="title">Build a PowerPoint file</Text>
  <CodeBlock id="command" style={{ height: 60 }}>npx pptx-ui build survey.tsx --out dist</CodeBlock>
  <Paragraph id="output">Open dist/survey.pptx to edit the slides in PowerPoint.</Paragraph>
</Column>`,
  ],
  Flowchart: [
    "Draw a process as native shapes and connectors, laid out automatically.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">How we review applications</Text>
  <Flowchart
    id="intake"
    width={864}
    height={320}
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
  />
</Column>`,
  ],
  FeatureRow: [
    "Pair a short marker with a title and supporting detail.",
    `<Column id="panel" style={{ gap: 24 }}>
  <Text id="headline" role="title">Before the count</Text>
  <FeatureRow id="arrive" mark="A" title="Arrive early" detail="Meet by the bridge before sunset." />
  <FeatureRow id="pair" mark="B" tone="accent" title="Work in pairs" detail="One person watches the sky while the other records the count." />
</Column>`,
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
  Mark: [
    "Add the presentation mark at a chosen size.",
    `<Row id="brand" style={{ gap: 24, alignItems: "center", justifyContent: "center" }}>
  <Mark id="symbol" size={88} tone="primary" />
  <Text id="name" role="display">River Watch</Text>
</Row>`,
  ],
  MetricCard: [
    "Pair a prominent value with its label and context.",
    `<Row id="sites" style={{ height: 248, gap: 20 }}>
  <MetricCard id="east" value="32" label="East bank" detail="Above the bridge" />
  <MetricCard id="west" value="19" label="West bank" detail="Over the reeds" tone="accent" />
</Row>`,
  ],
  MetricGridSlide: [
    "Compare a set of labeled metrics on one slide.",
    `<MetricGridSlide
  id="counts"
  eyebrow="Survey"
  title="Swifts by site"
  metrics={[
    { id: "east", value: "32", label: "East bank", detail: "Above the bridge" },
    { id: "west", value: "19", label: "West bank", detail: "Over the reeds" },
    { id: "mill", value: "14", label: "Mill pond", detail: "Near the footpath" },
  ]}
/>`,
  ],
  Pill: [
    "Add a compact text label to a region.",
    `<Row id="session" style={{ gap: 20, alignItems: "center", padding: 32, backgroundColor: "#DFF0EB" }}>
  <Heading id="name">Evening survey</Heading>
  <Pill id="status" tone="success" style={{ width: 132 }}>Survey complete</Pill>
</Row>`,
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
  Separator: [
    "Draw a hairline rule in the theme's border color.",
    `<Column id="schedule" style={{ gap: 22 }}>
  <Text id="title" role="title">The evening shift</Text>
  <Separator id="divider" />
  <Paragraph id="arrival">18:30   Meet at the old bridge</Paragraph>
  <Separator id="divider-two" />
  <Paragraph id="count">19:00   Begin the count on both banks</Paragraph>
</Column>`,
  ],
  SlideFooter: [
    "Place a source or page label at the foot of a slide.",
    `<Slide id="report" style={{ padding: 48, justifyContent: "space-between" }}>
  <Text id="title" role="display">Spring on the river</Text>
  <SlideFooter id="footer" left="River Watch · Field notes" right="April 2026" />
</Slide>`,
  ],
  SlideHeader: [
    "Give a slide a consistent eyebrow, title and optional description.",
    `<Column id="summary" style={{ gap: 28 }}>
  <SlideHeader id="heading" eyebrow="Results" title="More birds on the east bank"
    description="Peak counts from two simultaneous surveys at dusk." />
  <ProgressBar id="east" label="East bank" value={32} max={51} />
  <ProgressBar id="west" label="West bank" value={19} max={51} />
</Column>`,
  ],
  StepCard: [
    "Explain one numbered action and its expected output.",
    `<Row id="method" style={{ height: 292, gap: 20 }}>
  <StepCard id="observe" number={1} title="Observe" description="Count birds for ten minutes." output="One total per site" />
  <StepCard id="record" number={2} title="Record" description="Log the time and highest count." output="One field entry" tone="accent" />
</Row>`,
  ],
  Surface: [
    "Place content on a themed panel.",
    `<Surface id="notice" tone="muted" style={{ padding: 40, gap: 16 }}>
  <Heading id="site">Old bridge</Heading>
  <Paragraph id="directions">Follow the towpath to the red gate and look upstream.</Paragraph>
</Surface>`,
  ],
  TextBlock: [
    "Set a text role on a reusable block of copy.",
    `<Column id="field-note" style={{ gap: 14 }}>
  <TextBlock id="title" role="title">One river, two teams</TextBlock>
  <TextBlock id="method" role="body">We visited both banks at dusk and counted for ten minutes.</TextBlock>
</Column>`,
  ],
  Tailwind: [
    "Compile static presentation-safe utility classes inside a deck subtree into typed styles.",
    `<Tailwind>
  <Box id="summary" className="bg-card rounded-lg p-8 gap-4">
    <Text id="label" role="label" className="text-primary-ink">FIELD NOTES</Text>
    <Text id="headline" role="title" className="text-card-foreground">Six sites surveyed</Text>
    <Text id="detail" className="text-muted-foreground">Three visits per site in April</Text>
  </Box>
</Tailwind>`,
  ],
};

/** A fragment becomes a whole deck: decks as is, slides inside a deck, everything else on a slide. */
export function exampleDeckSource(fragment: string, name = ""): string {
  const indent = (source: string) => source.replace(/^./gmu, "  $&");
  const trimmed = fragment.trim();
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
  const asset = body.includes('"./swifts.jpg"')
    ? "// Save https://pptx-ui.vercel.app/examples/swifts.jpg beside this file.\n"
    : "";
  return `${asset}import { ${imports} } from "pptx-ui";\n\nexport default (\n${indent(body)}\n);\n`;
}
