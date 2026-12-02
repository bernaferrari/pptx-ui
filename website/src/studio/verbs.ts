import type { DeckPatch, DeckSpec } from "@pptx-ui/core";
import { survivesCompose as overlaySurvivesCompose, type FreeformBox, type PersistContext } from "./canvas-overlay";
import { createPlacePatch, createReorderPatch, createSetPropsPatch, createSetTextPatch } from "./patches";

export type CanvasVerb =
  | { readonly type: "select"; readonly nodeId: string }
  | { readonly type: "set-text"; readonly nodeId: string; readonly text: string }
  | { readonly type: "reorder"; readonly sourceId: string; readonly targetId: string }
  | { readonly type: "set-gap"; readonly nodeId: string; readonly gap: number }
  | {
      readonly type: "set-padding";
      readonly nodeId: string;
      readonly padding: readonly [number, number, number, number];
    }
  | { readonly type: "place"; readonly nodeId: string; readonly box: FreeformBox }
  | { readonly type: "return-to-flow"; readonly nodeId: string };

export type WritebackClass = "literal" | "pattern-adapter" | "generated-tsx" | "none";

export type { PersistContext };

export function survivesCompose(verb: CanvasVerb["type"], ctx: PersistContext): boolean {
  if (verb === "select") return true;
  if (verb === "return-to-flow") return overlaySurvivesCompose("return-to-flow", ctx);
  return overlaySurvivesCompose(verb, ctx);
}

export function writebackClass(_document: DeckSpec, verb: CanvasVerb): WritebackClass {
  if (verb.type === "select") return "none";
  if (verb.type === "reorder") return "pattern-adapter";
  if (verb.type === "set-text") {
    if (
      /--header--(?:eyebrow|title|description|page)$/u.test(verb.nodeId) ||
      /--metric-[A-Za-z0-9][A-Za-z0-9_-]*--(?:value|label|detail)$/u.test(verb.nodeId)
    ) {
      return "pattern-adapter";
    }
    return "literal";
  }
  return "generated-tsx";
}

export function writebackReason(verb: CanvasVerb): "ABSOLUTE_GEOMETRY" | "STYLE_OBJECT" | "RETURN_TO_FLOW" | undefined {
  if (verb.type === "place") return "ABSOLUTE_GEOMETRY";
  if (verb.type === "return-to-flow") return "RETURN_TO_FLOW";
  if (verb.type === "set-gap" || verb.type === "set-padding") return "STYLE_OBJECT";
  return undefined;
}

export function verbToPatch(document: DeckSpec, verb: Exclude<CanvasVerb, { type: "select" }>): DeckPatch {
  if (verb.type === "set-text") return createSetTextPatch(document, verb.nodeId, verb.text);
  if (verb.type === "reorder") return createReorderPatch(document, verb.sourceId, verb.targetId);
  if (verb.type === "set-gap") {
    const node = document.structure.nodes[verb.nodeId];
    const currentStyle =
      typeof node?.props.style === "object" && node.props.style !== null
        ? (node.props.style as Readonly<Record<string, unknown>>)
        : {};
    return createSetPropsPatch(
      document,
      verb.nodeId,
      { style: { ...currentStyle, gap: verb.gap } },
      [],
      `Set ${verb.nodeId} gap`,
    );
  }
  if (verb.type === "set-padding") {
    const node = document.structure.nodes[verb.nodeId];
    const currentStyle =
      typeof node?.props.style === "object" && node.props.style !== null
        ? (node.props.style as Readonly<Record<string, unknown>>)
        : {};
    return createSetPropsPatch(
      document,
      verb.nodeId,
      { style: { ...currentStyle, padding: verb.padding } },
      [],
      `Set ${verb.nodeId} padding`,
    );
  }
  if (verb.type === "place") return createPlacePatch(document, verb.nodeId, verb.box);
  throw new Error("Return to flow requires PlacementMemory; use createReturnToFlowPatch.");
}

export function generatedTsxReasonForPatch(
  patch: DeckPatch,
): "ABSOLUTE_GEOMETRY" | "STYLE_OBJECT" | "RETURN_TO_FLOW" | undefined {
  if (/^Return .+ to flow$/u.test(patch.reason ?? "")) return "RETURN_TO_FLOW";
  for (const operation of patch.operations) {
    if (operation.type !== "set-props") continue;
    const style = operation.props?.style;
    if (typeof style !== "object" || style === null || Array.isArray(style)) continue;
    const next = style as Readonly<Record<string, unknown>>;
    if (next.position === "absolute" && ("left" in next || "top" in next || "width" in next || "height" in next)) {
      return "ABSOLUTE_GEOMETRY";
    }
    return "STYLE_OBJECT";
  }
  return undefined;
}
