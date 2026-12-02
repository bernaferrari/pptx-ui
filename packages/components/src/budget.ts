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
