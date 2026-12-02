import type { DeckSpec, DeckSpecNode } from "@pptx-ui/core";
import { ancestorIds, nodeById } from "./selectors";

export function nodeStylePosition(node: DeckSpecNode | undefined): string | undefined {
  const style = node?.props.style;
  if (typeof style !== "object" || style === null) return undefined;
  const position = Reflect.get(style, "position");
  return typeof position === "string" ? position : undefined;
}

export function isPlacedNode(node: DeckSpecNode | undefined): boolean {
  return nodeStylePosition(node) === "absolute";
}

export function inspectorLayoutKicker(document: DeckSpec, slideId: string, nodeId: string | undefined): string {
  if (!nodeId) return "Inspector";
  const node = nodeById(document, nodeId);
  if (isPlacedNode(node)) return "Placed";
  const inMetricGrid =
    ancestorIds(document, nodeId).some((id) => {
      const role = nodeById(document, id)?.props.role;
      return typeof role === "string" && role.startsWith("pptx-ui.pattern/metric-grid");
    }) ||
    (typeof nodeById(document, `${slideId}--metrics--layout-wide`)?.props.role === "string" &&
      String(nodeById(document, `${slideId}--metrics--layout-wide`)?.props.role).startsWith(
        "pptx-ui.pattern/metric-grid",
      ) &&
      nodeId.startsWith(`${slideId}--metric-`));
  return inMetricGrid ? "In flow · Metric Grid" : "In flow";
}
