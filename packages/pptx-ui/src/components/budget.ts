import type { RawChild, RawElement } from "@pptx-ui/core";

export interface TextBudget {
  maxCharacters?: number;
  maxWords?: number;
  maxLines?: number;
}

export interface ContentBudget {
  title?: TextBudget;
  description?: TextBudget;
  items?: { min?: number; max?: number };
}

export interface BudgetIssue {
  field: string;
  message: string;
}

function inspectText(field: string, value: string, budget: TextBudget | undefined): BudgetIssue[] {
  if (!budget) return [];
  const issues: BudgetIssue[] = [];
  if (budget.maxCharacters !== undefined && value.length > budget.maxCharacters) {
    issues.push({ field, message: `${field} contains ${value.length} characters; budget is ${budget.maxCharacters}.` });
  }
  const words = value.trim() ? value.trim().split(/\s+/u).length : 0;
  if (budget.maxWords !== undefined && words > budget.maxWords) {
    issues.push({ field, message: `${field} contains ${words} words; budget is ${budget.maxWords}.` });
  }
  const explicitLines = value.replace(/\r\n?/gu, "\n").split("\n").length;
  if (budget.maxLines !== undefined && explicitLines > budget.maxLines) {
    issues.push({ field, message: `${field} contains ${explicitLines} explicit lines; budget is ${budget.maxLines}.` });
  }
  return issues;
}

export function inspectContentBudget(
  content: { title?: string; description?: string; itemCount?: number },
  budget: ContentBudget,
): BudgetIssue[] {
  const issues = [
    ...inspectText("title", content.title ?? "", budget.title),
    ...inspectText("description", content.description ?? "", budget.description),
  ];
  if (budget.items && content.itemCount !== undefined) {
    if (budget.items.min !== undefined && content.itemCount < budget.items.min) {
      issues.push({
        field: "items",
        message: `Expected at least ${budget.items.min} items; received ${content.itemCount}.`,
      });
    }
    if (budget.items.max !== undefined && content.itemCount > budget.items.max) {
      issues.push({
        field: "items",
        message: `Expected at most ${budget.items.max} items; received ${content.itemCount}.`,
      });
    }
  }
  return issues;
}

export function assertContentBudget(
  component: string,
  content: { title?: string; description?: string; itemCount?: number },
  budget: ContentBudget,
): void {
  const issues = inspectContentBudget(content, budget);
  if (issues.length > 0) {
    throw new Error(`${component} content budget exceeded:\n${issues.map((issue) => `- ${issue.message}`).join("\n")}`);
  }
}

/**
 * What a pattern does when content exceeds its budget. `error` (the default)
 * throws. `split` spreads repeated items over as many slides as the item
 * budget needs; text over budget still throws because splitting cannot fix it.
 */
export type OverBudgetStrategy = "error" | "split";

/** Opt-in budget handling shared by the item-based slide patterns. */
export interface ContentBudgetOptions {
  /** Defaults to `error`. */
  overBudget?: OverBudgetStrategy;
  /**
   * Rendered instead of the pattern when content is over budget and `split`
   * cannot fix it, for example a denser pattern or a table.
   */
  fallback?: (issues: readonly BudgetIssue[]) => RawChild;
}

export interface BudgetPart<Item> {
  /** Slide id: the pattern id for the first part, then `${id}--part-2` and so on. */
  readonly id: string;
  /** Title: unchanged on the first part, then suffixed `(2 of 3)` so every slide title stays unique. */
  readonly title: string;
  readonly items: readonly Item[];
  readonly part: number;
  readonly parts: number;
}

/** Split `items` into the fewest balanced chunks that each respect `min`/`max`, or `undefined`. */
export function splitItems<Item>(items: readonly Item[], limits: { min?: number; max?: number }): Item[][] | undefined {
  const max = limits.max;
  if (max === undefined || max < 1 || items.length <= max) return undefined;
  const parts = Math.ceil(items.length / max);
  const base = Math.floor(items.length / parts);
  const extra = items.length % parts;
  if (limits.min !== undefined && base < limits.min) return undefined;
  const chunks: Item[][] = [];
  let offset = 0;
  for (let part = 0; part < parts; part += 1) {
    const size = base + (part < extra ? 1 : 0);
    chunks.push(items.slice(offset, offset + size));
    offset += size;
  }
  return chunks;
}

function budgetError(component: string, issues: readonly BudgetIssue[], hint: string): Error {
  return new Error(
    `${component} content budget exceeded:\n${issues.map((issue) => `- ${issue.message}`).join("\n")}\n${hint}`,
  );
}

/**
 * Check a pattern's content against its budget and render it, applying the
 * author's explicit over-budget choice. Never shrinks or drops content.
 */
export function renderWithinBudget<Item>(
  component: string,
  content: { id: string; title: string; description?: string; items: readonly Item[] },
  budget: ContentBudget,
  options: ContentBudgetOptions,
  render: (part: BudgetPart<Item>) => RawElement,
): RawChild {
  const { id, title, description, items } = content;
  const issues = inspectContentBudget(
    { title, ...(description === undefined ? {} : { description }), itemCount: items.length },
    budget,
  );
  if (issues.length === 0) return render({ id, title, items, part: 1, parts: 1 });

  if (options.overBudget === "split" && issues.every((issue) => issue.field === "items")) {
    const chunks = budget.items ? splitItems(items, budget.items) : undefined;
    if (chunks) {
      return chunks.map((chunk, index) =>
        render({
          id: index === 0 ? id : `${id}--part-${index + 1}`,
          title: index === 0 ? title : `${title} (${index + 1} of ${chunks.length})`,
          items: chunk,
          part: index + 1,
          parts: chunks.length,
        }),
      );
    }
  }
  if (options.fallback) return options.fallback(issues);
  const splittable = issues.every((issue) => issue.field === "items");
  throw budgetError(
    component,
    issues,
    splittable && options.overBudget !== "split"
      ? 'Pass overBudget="split" to spread the items over several slides, or a fallback pattern.'
      : "Shorten the text, or pass a fallback pattern that fits this content.",
  );
}

/** One candidate for {@link chooseByBudget}: a budget and the pattern to render when content fits it. */
export interface BudgetCandidate<Content> {
  readonly name: string;
  readonly budget: ContentBudget;
  readonly render: (content: Content) => RawChild;
}

/**
 * Render the first candidate whose budget the content fits, in order. Use it to
 * step from a spacious pattern to denser ones as content grows.
 */
export function chooseByBudget<Content extends { title?: string; description?: string; itemCount?: number }>(
  content: Content,
  candidates: readonly BudgetCandidate<Content>[],
): RawChild {
  const rejected: string[] = [];
  for (const candidate of candidates) {
    const issues = inspectContentBudget(content, candidate.budget);
    if (issues.length === 0) return candidate.render(content);
    rejected.push(`${candidate.name}: ${issues.map((issue) => issue.message).join(" ")}`);
  }
  throw new Error(`No pattern fits this content:\n${rejected.map((line) => `- ${line}`).join("\n")}`);
}
