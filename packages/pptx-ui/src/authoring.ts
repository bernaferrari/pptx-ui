// Offline Node-only reference. The build extracts the installed React signatures
// and checks each example once. No compiler or project files are loaded at lookup.
import { readFileSync } from "node:fs";

export type AuthoringDetail = "brief" | "compact" | "full";

interface Prop {
  type: string;
  required: boolean;
  description?: string;
  typeDescription?: string;
}

export type AuthoringBudget = Record<
  string,
  { min?: number; max?: number; maxCharacters?: number; maxWords?: number; maxLines?: number }
>;

interface Summary {
  name: string;
  description: string;
  command: string;
}

export interface ComponentReference extends Summary {
  intent: string;
  required: string[];
  props?: Record<string, Prop>;
  budget?: AuthoringBudget;
  constraints?: string[];
  alternatives?: string[];
  import?: string;
  exportBehavior?: string;
  example?: string;
  source?: string;
}

interface Resource extends Summary {
  kind: "component" | "template" | "theme" | "guide";
  keywords: string;
}

export interface AuthoringCatalog {
  components: ComponentReference[];
  resources: Resource[];
}

let cache: AuthoringCatalog | undefined;
function catalog(): AuthoringCatalog {
  return (cache ??= JSON.parse(readFileSync(new URL("./authoring.json", import.meta.url), "utf8")) as AuthoringCatalog);
}

function checked(value: string, field: string): string {
  if (typeof value !== "string" || !value.trim()) throw new TypeError(`Provide a non-empty ${field}.`);
  return value.trim();
}

function reference(item: ComponentReference, detail: AuthoringDetail): ComponentReference {
  const { name, description, command, intent, required } = item;
  if (detail === "brief") return { name, description, command, intent, required: [...required] };
  if (detail === "full") return structuredClone(item);
  if (detail !== "compact") throw new TypeError('Choose "brief", "compact" or "full" for detail.');
  const { source: _, ...compact } = item;
  return structuredClone({
    ...compact,
    props: Object.fromEntries(
      Object.entries(item.props ?? {}).map(([key, { type, required }]) => [key, { type, required }]),
    ),
  });
}

/** Look up one exported React component. Full detail includes a complete example deck. */
export function component(name: string, detail: AuthoringDetail = "compact"): ComponentReference {
  const normalized = checked(name, "component name").toLowerCase();
  const entry = catalog().components.find((item) => item.name.toLowerCase() === normalized);
  if (!entry) throw new Error(`Unknown component "${name}". Run pptx-ui guide components to list available names.`);
  return reference(entry, detail);
}

/** Browse component summaries by default. Use compact for constraints or full for source. */
export function listComponents(detail: AuthoringDetail = "brief") {
  const components = catalog().components.map((item) => reference(item, detail));
  return { total: components.length, components };
}

function words(text: string): string[] {
  return (
    text
      .replace(/([A-Z]+)([A-Z][a-z]{2,})/gu, "$1 $2")
      .replace(/([a-z])([A-Z])/gu, "$1 $2")
      .toLowerCase()
      .match(/[\p{L}\p{N}]+/gu) ?? []
  );
}

const stop = new Set([
  "a",
  "an",
  "the",
  "with",
  "to",
  "i",
  "my",
  "of",
  "for",
  "on",
  "in",
  "from",
  "and",
  "or",
  "show",
  "how",
  "do",
  "me",
  "make",
  "create",
  "build",
  "use",
  "using",
  "need",
  "want",
  "about",
]);
function stem(word: string) {
  return word.length > 3 && !word.endsWith("ss") ? word.replace(/s$/u, "") : word;
}

// Limit fuzzy matching to a single typo in a catalog name. Avoid short
// matches like "bar" -> "Badge" or changing free text into a new intent.
function typo(a: string, b: string): boolean {
  if (Math.min(a.length, b.length) < 4 || Math.abs(a.length - b.length) > 1) return false;
  if (a.length > b.length) return typo(b, a);
  let i = 0;
  while (i < a.length && a[i] === b[i]) i++;
  if (a.length < b.length) return a.slice(i) === b.slice(i + 1);
  return (
    a.slice(i + 1) === b.slice(i + 1) || (a[i] === b[i + 1] && a[i + 1] === b[i] && a.slice(i + 2) === b.slice(i + 2))
  );
}

interface Indexed {
  resource: Resource;
  names: string[];
  hints: Set<string>;
  text: Set<string>;
}
let index: Indexed[] | undefined;
function ranked(query: string, kind?: Resource["kind"]) {
  index ??= catalog().resources.map((resource) => ({
    resource,
    names: words(resource.name).map(stem),
    hints: new Set(words(resource.keywords).map(stem)),
    text: new Set(words(resource.description).map(stem)),
  }));
  const tokens = [
    ...new Set(
      words(query)
        .filter((word) => !stop.has(word))
        .map(stem),
    ),
  ];
  const joined = tokens.join("");
  return index
    .filter((entry) => !kind || entry.resource.kind === kind)
    .map(({ resource, names, hints, text }) => {
      const exact = names.join("") === joined || resource.name.toLowerCase() === joined;
      let score = exact ? 100 : typo(joined, names.join("")) ? 6 : 0;
      for (const token of tokens) {
        if (tokens.length > 1 && (token === "slide" || token === "deck")) continue;
        if (resource.name.toLowerCase() === token) score += 15;
        else if (names.includes(token)) score += 12;
        else if (hints.has(token)) score += 8;
        else if (text.has(token)) score += 3;
        else if (token.length >= 4 && names.some((name) => name.startsWith(token))) score += 2;
        else if (names.some((name) => typo(token, name))) score += 1;
      }
      return { resource, score };
    })
    .filter((match) => match.score > 0)
    .sort((a, b) => b.score - a.score || a.resource.name.localeCompare(b.resource.name, "en"));
}

function hit({ kind, name, description, command }: Resource) {
  return { kind, name, description, command };
}

/** Rank installed components, templates, themes and guides without a network request. */
export function search(query: string, limit = 8) {
  query = checked(query, "query");
  if (!Number.isInteger(limit) || limit < 1 || limit > 100)
    throw new RangeError("Search limit must be an integer from 1 to 100.");
  const matches = ranked(query);
  return { query, total: matches.length, results: matches.slice(0, limit).map(({ resource }) => hit(resource)) };
}

type Step = [component: string, intent: string];

const opening: Step = ["TitleSlide", "State the main takeaway and who it concerns."];
const decision: Step = ["BulletsSlide", "Name the decision, the owner and the next action."];
const outlines: Record<string, Step[]> = {
  executive: [
    opening,
    ["MetricGridSlide", "Summarize the measures that affect the decision."],
    ["ComparisonSlide", "Compare the options and recommend one."],
    ["Table", "Document costs and assumptions with their units."],
    decision,
  ],
  venture: [
    opening,
    ["QuoteSlide", "Open with a verified customer problem and its source."],
    ["ImageTextSlide", "Show how the product solves that problem."],
    ["MetricGridSlide", "Quantify traction and unit economics."],
    ["Roadmap", "Connect the funding request to delivery milestones."],
    decision,
  ],
  research: [
    opening,
    ["EvidenceGapContributionSlide", "Describe the question and the gap in prior work."],
    ["PipelineSlide", "Explain the study method and sampling procedure."],
    ["Chart", "Plot the observations with units and a source."],
    ["BulletsSlide", "Report limitations and the next experiment."],
  ],
  product: [
    opening,
    ["ImageTextSlide", "Show the product in use."],
    ["PipelineSlide", "Walk through the main user task."],
    ["ComparisonTable", "Compare outcomes against the previous workflow."],
    ["Roadmap", "List launch milestones and follow-up work."],
  ],
  annual: [
    opening,
    ["Timeline", "Place the year's milestones in order."],
    ["MetricGridSlide", "Report outcomes against last year."],
    ["QuoteSlide", "Credit a participant for an approved quotation."],
    ["BulletsSlide", "List commitments for the coming year."],
  ],
  editorial: [
    opening,
    ["ImageTextSlide", "Introduce the people and place."],
    ["Table", "Show the figures behind the story."],
    ["QuoteSlide", "Credit a first-hand account."],
    ["BulletsSlide", "Give readers a way to participate."],
  ],
  midnight: [
    opening,
    ["Chart", "Plot the trend and label the units."],
    ["ComparisonTable", "Compare scenarios on the same measures."],
    ["WaterfallChart", "Explain the change in the total."],
    decision,
  ],
  japanese: [
    opening,
    ["ImageTextSlide", "Show the site and the design brief."],
    ["TwoColumnSlide", "Pair a plan with a description of the space."],
    ["ComparisonSlide", "Compare material choices."],
    ["ImageTextSlide", "Close with a view of the finished space."],
  ],
  swiss: [
    opening,
    ["ImageTextSlide", "Show the object and the need it serves."],
    ["TwoColumnSlide", "Explain the form alongside a detail view."],
    ["Table", "List dimensions and specifications."],
    ["ComparisonSlide", "Compare the finishes."],
  ],
  studio: [
    opening,
    ["ImageTextSlide", "Introduce the visual identity."],
    ["TwoColumnSlide", "Pair type and color specimens."],
    ["ComparisonSlide", "Compare two applications of the design."],
    decision,
  ],
};

/** A local outline. It suggests evidence to collect and never supplies invented figures. */
export function plan(query: string) {
  query = checked(query, "query");
  // A passing mention in a sample deck's description is not enough to
  // specialize the whole outline (e.g. a project schedule vs an energy report).
  const candidate = ranked(query, "template")[0];
  const recommended = candidate && candidate.score >= 8 ? candidate.resource : undefined;
  const template = recommended ?? catalog().resources.find((r) => r.kind === "template" && r.name === "executive");
  if (!template) throw new Error("The bundled executive template is missing.");
  const outline = recommended && outlines[template.name];
  const steps: Step[] = outline
    ? [...outline]
    : [opening, ["TwoColumnSlide", "Pair the main claim with supporting evidence."], decision];
  const best = ranked(query, "component").find(({ resource }) => resource.name !== "Deck" && resource.name !== "Slide");
  if (best && best.score >= 8 && !steps.some(([name]) => name === best.resource.name)) {
    const item = component(best.resource.name, "brief");
    if (item.name === "HeroSlide" && best.score >= 12) steps[0] = [item.name, opening[1]];
    else if (
      (item.intent === "slide" && best.score >= 12) ||
      item.intent === "data" ||
      (item.intent === "diagram" && item.name !== "Connector")
    ) {
      steps.splice(steps.length - 1, 0, [item.name, item.description]);
    }
  }
  const slides = steps.map(([name, intent], i) => {
    const entry = component(name);
    return {
      id: `slide-${i + 1}`,
      intent,
      component: name,
      placement: entry.intent === "slide" ? "Deck" : "Slide",
      required: entry.required,
      budget: entry.budget,
      alternatives: entry.alternatives,
      constraints: entry.constraints,
      command: entry.command,
    };
  });
  return {
    query,
    template: hit(template),
    slides,
    checks: [
      "Replace sample content with verified facts and cite the sources.",
      "Give each slide and editable object a unique, stable id.",
      "Run pptx-ui lint deck.tsx, then pptx-ui build deck.tsx --out dist.",
      "Inspect the preview and open the export in the intended viewer.",
    ],
  };
}
