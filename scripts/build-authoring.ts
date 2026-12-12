// Build the offline reference from the same checked examples and public React
// declarations used by the docs site. Only the JSON ships in the Node package.
import { readFileSync, writeFileSync } from "node:fs";
import { componentPages } from "../website/scripts/docs-catalog.ts";
import { componentExamples, exampleDeckSource } from "../website/scripts/component-examples.ts";
import { templates } from "../examples/gallery/templates.ts";
import type { AuthoringBudget, AuthoringCatalog } from "../packages/pptx-ui/src/authoring.ts";
import type { RegistryIndex, RegistryItem } from "@pptx-ui/cli/registry";

const registry = new URL("../registry/registry.json", import.meta.url);
const entries: RegistryIndex = JSON.parse(readFileSync(registry, "utf8"));
const catalog: AuthoringCatalog = { components: [], resources: [] };

const pair = (min: number, max: number) => ({ min, max });
const text = (maxCharacters: number, maxWords?: number, maxLines?: number) => ({
  maxCharacters,
  ...(maxWords ? { maxWords } : {}),
  ...(maxLines ? { maxLines } : {}),
});
const singleLine = (maxCharacters: number) => text(maxCharacters, undefined, 1);
const standard = { title: text(82, 13), description: text(180, 28) };
const budgets: Record<string, AuthoringBudget> = {
  TitleSlide: { title: text(90, 14), subtitle: text(200, 32) },
  SectionSlide: { title: text(60, 9), description: text(160, 26) },
  AgendaSlide: { title: text(40, 6), items: pair(2, 8) },
  HeroSlide: { title: text(78, 12, 2), description: text(190, 30, 3) },
  BulletsSlide: { ...standard, items: pair(1, 7), "items[]": text(140) },
  PipelineSlide: { title: text(80, 13), description: text(180, 28), steps: pair(3, 4) },
  ComparisonSlide: {
    title: text(82, 13),
    verdict: text(140, 24),
    "left.items": pair(1, 5),
    "right.items": pair(1, 5),
    "left.title": text(40, 6),
    "right.title": text(40, 6),
    "left.items[]": text(100),
    "right.items[]": text(100),
  },
  TwoColumnSlide: standard,
  ImageTextSlide: { title: text(70, 11), body: { ...text(320, 55), max: 5 }, "body[]": text(120) },
  QuoteSlide: { author: text(60), quote: text(260, 48) },
  Kpi: { label: text(64, undefined, 1), value: text(32, undefined, 1), trend: pair(2, 32) },
  ProgressBar: { label: text(80, undefined, 1) },
  Callout: { title: text(72, undefined, 1), children: text(320, undefined, 5) },
  Footnote: { children: text(240, undefined, 3) },
  Timeline: {
    items: pair(2, 5),
    "items[].date": singleLine(16),
    "items[].title": singleLine(48),
    "items[].description": singleLine(76),
  },
  Roadmap: {
    phases: pair(2, 4),
    "phases[].title": singleLine(24),
    "phases[].items": pair(1, 4),
    "phases[].items[]": singleLine(42),
  },
  Gantt: { periods: pair(2, 12), tasks: pair(1, 7), "periods[]": singleLine(12), "tasks[].label": singleLine(24) },
  ComparisonTable: {
    columns: pair(2, 4),
    rows: pair(1, 7),
    "columns[]": singleLine(24),
    rowHeader: singleLine(24),
    "rows[].label": singleLine(28),
    "rows[].values[]": singleLine(32),
  },
  OrgChart: { people: pair(1, 15), "people[].name": singleLine(24), "people[].role": singleLine(28) },
  Funnel: { stages: pair(2, 8), "stages[].label": singleLine(36) },
  WaterfallChart: {
    changes: pair(1, 8),
    startLabel: singleLine(36),
    endLabel: singleLine(36),
    "changes[].label": singleLine(36),
  },
  Split: { children: pair(2, 2) },
};
for (const entry of entries.items) {
  const item: RegistryItem = JSON.parse(readFileSync(new URL(entry.path, registry), "utf8"));
  if (item.type === "registry:theme" || item.name.endsWith("-theme")) {
    catalog.resources.push({
      kind: "theme",
      name: item.name,
      description: item.description ?? item.title,
      command: "pptx-ui add " + item.name,
      keywords: "theme brand colors palette",
    });
  }
  const { component, contentBudget } = item.metadata ?? {};
  // Recipe budgets on primitives (such as a quote layout built with Text)
  // constrain that example alone. Only map the actual exported slide patterns.
  if ((component === "MetricGridSlide" || component === "EvidenceGapContributionSlide") && contentBudget) {
    const { items, ...fields } = contentBudget as AuthoringBudget;
    const list = component === "MetricGridSlide" ? "metrics" : "evidence";
    budgets[component] = { ...fields, ...(items ? { [list]: items } : {}) };
  }
}

const aliases: Record<string, string> = {
  Chart: "plot graph bar column area scatter doughnut pie line trend series data growth time",
  Table: "spreadsheet data grid cells numbers rows ledger",
  ComparisonTable: "compare matrix features pricing competitors alternatives",
  ComparisonSlide: "compare options tradeoffs pros cons versus before after recommendation",
  TwoColumnSlide: "side by side evidence explanation",
  Split: "side by side ratio columns proportions",
  TitleSlide: "cover opening introduction",
  HeroSlide: "cover pitch opening code",
  QuoteSlide: "testimonial quotation customer pull quote",
  EvidenceGapContributionSlide: "research academic synthesis literature review",
  Kpi: "kpi metric dashboard sparkline trend growth indicator revenue",
  MetricGridSlide: "kpis metrics numbers dashboard quarter financial summary results scorecard",
  PipelineSlide: "process steps workflow sequence",
  Flowchart: "diagram workflow decision tree branching arrows process",
  OrgChart: "organization organisational organizational structure hierarchy reporting team manager",
  Gantt: "project schedule task duration dependencies dates chart",
  Timeline: "milestones history chronology dates events",
  Roadmap: "phases priorities product strategy now next later",
  Funnel: "conversion sales acquisition stages pipeline retention chart",
  WaterfallChart: "bridge variance revenue profit loss changes reconciliation growth",
  ProgressBar: "goal completion tracker percentage",
  Footnote: "citation attribution source reference",
  Notes: "speaker presenter script",
  ImageTextSlide: "image photo picture alongside caption",
  Image: "photo picture svg png jpeg",
  Tailwind: "classes utilities styling",
  Text: "typography fonts text wrapping",
  List: "bullets numbered outline",
  Icon: "symbol tick check arrow",
  Callout: "highlight takeaway warning",
};
const constraints: Record<string, string> = {
  Split: "Supply two elements. The gap is reserved before dividing the remaining width.",
  AspectRatio: "Give a fixed width in points and a positive width-to-height ratio.",
  Cluster: "Items stay in one row. Use Grid for multiple rows.",
  Table: "Provide one value per column in each row. Keep total column widths within the table frame.",
  Chart:
    "Supply one value per category in each series. Google Slides may import the editable PowerPoint chart as an image.",
  ComparisonTable: "Use distinct column names and a value for every column.",
  Image: "Supply alt text or mark the image decorative. Node exports require an explicit allowlist for remote images.",
  ImageTextSlide: "Supply a source and alt text. Use a paragraph or a list for the body.",
  Tailwind: "Wrap every nonempty className in Tailwind. Use only supported utilities for a fixed canvas.",
  ListItem: "Place inside List. Levels run from 0 through 4.",
  Span: "Use inside Text or ListItem. Set font size on the parent.",
  Link: "Use https, http or mailto links within editable text.",
  Flowchart: "Use unique node IDs and connect existing nodes.",
  Connector: "Reference existing nodes by their explicit IDs.",
  Timeline: "Give every milestone a stable ID. The current milestone must exist.",
  Gantt: "Use unique periods in chronological order and inclusive task endpoints.",
  Roadmap: "Give each phase a stable ID and reference an existing phase for current.",
  Kpi: "Provide finite values in chronological order for the trend. Delta is a percentage.",
  OrgChart: "Require one root and unique IDs. Every manager must exist and reporting lines must be acyclic.",
  Funnel:
    "Begin with a positive value and keep counts non-negative and non-increasing. Allow at least 360 points of width and 32 points of height per stage.",
  WaterfallChart:
    "Supply a starting value and signed changes. The closing total is calculated. Allow at least 72 points per bar including both totals and 144 points of height.",
  TwoColumnSlide: "Use a split between 0.25 and 0.75.",
  AgendaSlide: "The current item is a zero-based index.",
  MetricGridSlide: "Give every metric a unique stable ID.",
  Grid: "Use a positive integer column count. Children must fit the requested rows.",
};
const families: Record<string, string[]> = {
  slide: [
    "TitleSlide",
    "HeroSlide",
    "SectionSlide",
    "AgendaSlide",
    "BulletsSlide",
    "TwoColumnSlide",
    "ImageTextSlide",
    "QuoteSlide",
    "MetricGridSlide",
    "ComparisonSlide",
    "PipelineSlide",
    "EvidenceGapContributionSlide",
  ],
  data: ["Table", "Chart", "ComparisonTable", "MetricCard", "Kpi", "ProgressBar", "WaterfallChart", "Funnel"],
  diagram: ["Flowchart", "Timeline", "Gantt", "Roadmap", "OrgChart", "Connector"],
  text: [
    "Text",
    "Paragraph",
    "Eyebrow",
    "Heading",
    "List",
    "ListItem",
    "Span",
    "Strong",
    "Em",
    "Link",
    "TextBlock",
    "CodeBlock",
    "Footnote",
  ],
  layout: [
    "Column",
    "Row",
    "Split",
    "Grid",
    "Center",
    "Spacer",
    "Inset",
    "Cluster",
    "AspectRatio",
    "Box",
    "Stack",
    "Group",
  ],
  structure: ["Deck", "Slide", "ThemeProvider", "Tailwind", "Notes"],
};
const peers = [
  "Kpi MetricCard MetricGridSlide ProgressBar",
  "Chart Table WaterfallChart Funnel",
  "TitleSlide HeroSlide SectionSlide",
  "AgendaSlide BulletsSlide PipelineSlide Timeline",
  "ImageTextSlide TwoColumnSlide ComparisonSlide EvidenceGapContributionSlide",
  "Timeline Roadmap Gantt PipelineSlide",
  "Flowchart OrgChart Connector",
  "ComparisonTable ComparisonSlide Table",
  "SlideHeader Heading Eyebrow",
  "Footnote SlideFooter Notes",
  "Split Grid Row Column Cluster",
  "Box Center Inset Surface Stack Group AspectRatio",
  "Text Heading Paragraph TextBlock",
  "Span Strong Em Link",
  "List ListItem BulletsSlide",
  "Image ImageTextSlide",
  "Line Connector Separator",
  "Shape Icon Mark",
  "QuoteSlide Callout Card",
  "Badge Pill Icon Mark",
].map((group) => group.split(" "));

const tableExport = "Native editable PowerPoint table. The HTML preview approximates cell layout.";
const pictureExport = "A PowerPoint picture. Cropping and scaling can vary by viewer and export profile.";
const connectorExport = "Editable PowerPoint connectors linked to the referenced objects.";
const shapeExport =
  "Editable PowerPoint shapes and labels. Values are drawn as geometry without an embedded chart workbook.";
const exportsByName: Record<string, string> = {
  Chart: "Native editable PowerPoint chart with embedded data. The HTML preview approximates axes and labels.",
  ComparisonTable: tableExport,
  Table: tableExport,
  Image: pictureExport,
  ImageTextSlide: "Editable text and a picture. Cropping may vary by viewer.",
  Connector: connectorExport,
  Flowchart: "Editable shapes and text. " + connectorExport,
  OrgChart: "Editable shapes and text. " + connectorExport,
  WaterfallChart: shapeExport,
  Funnel: shapeExport,
  Kpi: shapeExport,
  Link: "Editable text with a native hyperlink.",
  Notes: "PowerPoint speaker notes outside the slide canvas.",
  Deck: "PowerPoint presentation with native slides.",
  Slide: "PowerPoint slide containing the authored objects.",
  ThemeProvider: "Resolves semantic tokens on child objects before export.",
  Tailwind: "Compiles supported utilities to presentation styles before layout.",
};
function behavior(name: string, intent: string): string {
  if (exportsByName[name]) return exportsByName[name];
  if (intent === "layout") return "Positions child objects in points. The layout rules are resolved before export.";
  if (intent === "text") return "Editable PowerPoint text. Fonts and line metrics can vary by viewer.";
  if (["Icon", "Mark", "Line", "Shape", "Separator"].includes(name)) return "Editable PowerPoint geometry.";
  return "Composed of native slide objects. Text stays editable and viewer typography may vary.";
}

for (const page of componentPages()) {
  const { title: name, props, description } = page;
  if (!props || !description) throw new Error("Missing documentation for " + name);
  const intent = Object.keys(families).find((key) => families[key]!.includes(name)) ?? "element";
  const alternatives = [...new Set(peers.filter((group) => group.includes(name)).flat())].filter(
    (other) => other !== name,
  );
  const command = "pptx-ui component " + name;
  const budget = budgets[name] ?? {};
  for (const key of Object.keys(budget)) {
    if (!Object.hasOwn(props, key.split(/[.[]/u)[0]!)) throw new Error(`Unknown prop in ${name} budget: ${key}`);
  }
  const rules: string[] = [];
  if (constraints[name]) rules.push(constraints[name]);
  if (props.overBudget) rules.push('Use overBudget="split" for excess items. Shorten text that exceeds its budget.');
  if (intent === "slide") rules.push("Place directly inside Deck.");
  catalog.components.push({
    name,
    description,
    intent,
    command,
    required: Object.keys(props).filter((key) => props[key]!.required),
    props,
    budget,
    constraints: rules,
    alternatives,
    import: `import { ${name} } from "pptx-ui";`,
    exportBehavior: behavior(name, intent),
    example: componentExamples[name]![1],
    source: exampleDeckSource(componentExamples[name]![1], name),
  });
  catalog.resources.push({ kind: "component", name, description, command, keywords: aliases[name] ?? "" });
}
for (const name of [
  ...Object.keys(budgets),
  ...Object.keys(constraints),
  ...Object.keys(aliases),
  ...Object.keys(exportsByName),
  ...peers.flat(),
]) {
  if (!Object.hasOwn(componentExamples, name)) throw new Error("Unknown authoring component " + name);
}
const templateHints: Record<string, string> = {
  executive: "board leadership quarterly business review QBR report financial budget decision strategy proposal",
  venture: "startup investor seed pitch fundraising traction capital raise SaaS",
  product: "product launch demo release roadmap app software",
  research: "academic science scientific statistics paper hypothesis methods results poster study",
  editorial: "magazine narrative journalism story article",
  annual: "annual report yearly impact year review sustainability",
  japanese: "architecture minimal calm stone interior building",
  swiss: "swiss industrial minimalist grid typography",
  midnight: "dark dashboard analytics energy data night",
  studio: "creative agency brand identity festival portfolio",
};
for (const { slug, description, title, collection, group } of templates) {
  catalog.resources.push({
    kind: "template",
    name: slug,
    description: `${title}. ${description}`,
    command: "pptx-ui init my-deck --template " + slug,
    keywords: `template ${group} ${collection} ${templateHints[slug] ?? ""}`,
  });
}
for (const [name, description] of Object.entries({
  authoring: "Author slides in React with native objects, stable IDs, rich text and lists.",
  editing: "Edit by ID using revision-checked patches and undo.",
  theming: "Import a shadcn CSS palette and apply brand colors.",
  typography: "Choose fonts, set text roles and handle overflow and line breaks.",
  capabilities: "Check which renderer features are supported in HTML and PowerPoint.",
  illustration: "Build an illustrated lesson with editable shapes.",
  example: "Study a three-slide briefing with a comparison and decision.",
  components: "Browse all React component names and complete TSX examples.",
  index: "Start with the offline guide to deck creation, export and agent tools.",
})) {
  catalog.resources.push({
    kind: "guide",
    name,
    description,
    command: "pptx-ui guide " + name,
    keywords: "guide docs documentation tutorial",
  });
}
writeFileSync(new URL("../packages/pptx-ui/dist/authoring.json", import.meta.url), JSON.stringify(catalog) + "\n");
console.log(
  `Built the offline reference for ${catalog.components.length} components and ${templates.length} templates.`,
);
