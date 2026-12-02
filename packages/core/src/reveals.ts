import type { LayoutDeck, LayoutNode, LayoutSlide, RawChild } from "./types.js";

export type RevealSteps = readonly (readonly string[])[];

export function validateReveals(steps: RevealSteps, children: readonly RawChild[], slideId: string): void {
  const fail = (message: string): never => {
    throw new Error(`Invalid reveals on slide "${slideId}": ${message}`);
  };
  if (!Array.isArray(steps)) fail("expected an array of steps");
  const targets = new Set<string>();
  for (const step of steps) {
    if (!Array.isArray(step) || !step.length) fail("each step needs at least one target");
    for (const id of step) {
      if (typeof id !== "string" || !id || targets.has(id)) fail(`invalid or repeated target ${String(id)}`);
      targets.add(id);
    }
  }
  const found = new Set<string>();
  function visit(child: RawChild, nested: boolean) {
    if (Array.isArray(child)) {
      child.forEach((item) => visit(item, nested));
      return;
    }
    if (!child || typeof child !== "object" || !("props" in child)) return;
    const id = child.props.id;
    const selected = typeof id === "string" && targets.has(id);
    if (selected) {
      if (nested || found.has(id) || ["theme", "notes"].includes(child.type)) fail(`ambiguous target "${id}"`);
      found.add(id);
    }
    child.children.forEach((item) => visit(item, nested || selected));
  }
  children.forEach((child) => visit(child, false));
  for (const id of targets) if (!found.has(id)) fail(`missing explicit object ID "${id}"`);
}

/** Expand after layout so later reveals cannot move an earlier object. */
export function revealFrames(deck: LayoutDeck): LayoutDeck {
  if (!deck.slides.some((slide) => slide.reveals?.length)) return deck;
  const ids = new Set(deck.slides.map((slide) => slide.id));
  return {
    ...deck,
    slides: deck.slides.flatMap((slide) => {
      const { reveals, ...base } = slide;
      if (!reveals?.length) return [slide];
      const hidden = new Set(reveals.flat());
      function visible(nodes: LayoutNode[]): LayoutNode[] {
        return nodes
          .filter((node) => !hidden.has(node.id))
          .map((node) => ({ ...node, children: visible(node.children) }));
      }
      const frames: LayoutSlide[] = [];
      for (const [index, step] of reveals.entries()) {
        let id = `${slide.id}--build-${index}`;
        while (ids.has(id)) id += "-";
        ids.add(id);
        frames.push({ ...base, id, nodes: visible(slide.nodes) });
        step.forEach((target) => hidden.delete(target));
      }
      return [...frames, base];
    }),
  };
}
