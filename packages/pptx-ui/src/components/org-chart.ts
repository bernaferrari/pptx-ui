import type { RawElement } from "@pptx-ui/core";
import { assertContentBudget } from "./budget.js";
import { Flowchart, type FlowchartProps } from "./flowchart.js";

export interface OrgChartProps extends Pick<FlowchartProps, "id" | "width" | "height" | "style"> {
  /** One person has no manager. Everyone else refers to a manager by ID, in any order. */
  people: readonly { id: string; name: string; role?: string; reportsTo?: string }[];
}

/** Lay out a reporting tree with individually editable names, roles and editable lines. */
export function OrgChart({ people, ...frame }: OrgChartProps): RawElement {
  const label = `OrgChart ${frame.id}`;
  assertContentBudget(label, { itemCount: people.length }, { items: { min: 1, max: 15 } });
  const managers = new Map(people.map((person) => [person.id, person.reportsTo]));
  if (managers.size !== people.length) throw new Error(`${label} requires unique person IDs.`);
  if (people.filter((person) => person.reportsTo === undefined).length !== 1)
    throw new Error(`${label} requires exactly one person without a manager.`);
  for (const person of people) {
    if (!person.name.trim()) throw new Error(`${label} needs a name for ${person.id}.`);
    assertContentBudget(
      `${label} ${person.id}`,
      { title: person.name, description: person.role ?? "" },
      { title: { maxCharacters: 24, maxLines: 1 }, description: { maxCharacters: 28, maxLines: 1 } },
    );
    const seen = new Set<string>();
    let next: string | undefined = person.id;
    while (next !== undefined) {
      if (!managers.has(next)) throw new Error(`${label} names an unknown manager "${next}".`);
      if (seen.has(next)) throw new Error(`${label} has a reporting cycle at "${next}".`);
      seen.add(next);
      next = managers.get(next);
    }
  }
  return Flowchart({
    width: 840,
    height: 360,
    ...frame,
    direction: "down",
    nodeWidth: 186,
    gap: 20,
    rankGap: 46,
    nodes: people.map(({ id, name, role, reportsTo }) => ({
      id,
      label: name,
      ...(role === undefined ? {} : { detail: role }),
      tone: reportsTo === undefined ? "primary" : "neutral",
    })),
    edges: people.flatMap(({ id, reportsTo }) => (reportsTo === undefined ? [] : [{ from: reportsTo, to: id }])),
  });
}
