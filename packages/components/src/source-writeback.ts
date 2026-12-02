import type {
  DeckOperation,
  DeckPatch,
  DeckSpec,
  PatchNode,
  PatternLiteralValue,
  PatternSourceEdit,
  PatternSourceEditAdapter,
  RawChild,
  RawElement,
  SerializedRawChild,
  SerializedRawElement,
} from "@pptx-ui/core";

type Metric = {
  id: string;
  value: string;
  label: string;
  detail?: string;
  tone?: "primary" | "accent" | "info" | "warning";
};

function textOf(document: DeckSpec, id: string): string | undefined {
  const value = document.data[id];
  return typeof value === "string" ? value : undefined;
}

function childElements(node: PatchNode): readonly (RawElement | SerializedRawElement)[] {
  return node.children.filter(
    (child): child is RawElement | SerializedRawElement =>
      typeof child === "object" && child !== null && !Array.isArray(child) && "type" in child,
  );
}

function nodeId(node: PatchNode): string | undefined {
  const id = node.props.id;
  return typeof id === "string" ? id : undefined;
}

function literalText(node: RawElement | SerializedRawElement): string | undefined {
  const child = node.children.find(
    (item: RawChild | SerializedRawChild) => typeof item === "string" || typeof item === "number",
  );
  return typeof child === "string" || typeof child === "number" ? String(child) : undefined;
}

function toneOf(value: unknown): Metric["tone"] | undefined {
  if (typeof value === "object" && value !== null && (value as { kind?: unknown }).kind === "token") {
    const path = (value as { path?: unknown }).path;
    if (path === "colors.primary") return "primary";
    if (path === "colors.accent") return "accent";
    if (path === "colors.info") return "info";
    if (path === "colors.warning") return "warning";
  }
  return undefined;
}

function metricFromPatchNode(node: PatchNode): Metric | undefined {
  const id = nodeId(node);
  const match = id === undefined ? undefined : /--metric-([A-Za-z0-9][A-Za-z0-9_-]*)$/u.exec(id);
  if (!match) return undefined;
  const metricId = match[1]!;
  const descendants: (RawElement | SerializedRawElement)[] = [];
  function visit(element: RawElement | SerializedRawElement): void {
    descendants.push(element);
    for (const child of childElements(element)) visit(child);
  }
  visit(node);
  const findText = (suffix: string) => {
    const target = descendants.find((item) => nodeId(item) === `${id}--${suffix}`);
    return target === undefined ? undefined : literalText(target);
  };
  const value = findText("value");
  const label = findText("label");
  if (value === undefined || label === undefined) return undefined;
  const detail = findText("detail");
  const accent = descendants.find((item) => nodeId(item) === `${id}--accent`);
  const tone = toneOf(accent?.props.fill);
  return {
    id: metricId,
    value,
    label,
    ...(detail === undefined ? {} : { detail }),
    ...(tone === undefined ? {} : { tone }),
  };
}

function invocationIdFromTarget(target: string): string | undefined {
  const header = /^(.*?)--header--(?:eyebrow|title|description|page)$/u.exec(target);
  if (header) return header[1];
  const metric = /^(.*?)--metric-[A-Za-z0-9][A-Za-z0-9_-]*(?:--(?:value|label|detail|accent))?$/u.exec(target);
  if (metric) return metric[1];
  const wide = /^(.*?)--metrics--layout-wide$/u.exec(target);
  if (wide) return wide[1];
  const portrait = /^(.*?)--metrics--layout-portrait$/u.exec(target);
  if (portrait) return portrait[1];
  const portraitRow = /^(.*?)--metrics-row-\d+--layout-portrait$/u.exec(target);
  if (portraitRow) return portraitRow[1];
  const metrics = /^(.*?)--metrics$/u.exec(target);
  return metrics?.[1];
}

function invocationIdFor(operation: DeckOperation): string | undefined {
  if (operation.type === "insert-child") {
    const inserted = nodeId(operation.node);
    return (
      (inserted === undefined ? undefined : invocationIdFromTarget(inserted)) ??
      invocationIdFromTarget(operation.parentId)
    );
  }
  return invocationIdFromTarget(operation.targetId);
}

function isMetricGridInsertParent(parentId: string, invocationId: string): boolean {
  if (parentId === `${invocationId}--metrics--layout-wide`) return true;
  if (parentId === `${invocationId}--metrics`) return true;
  if (parentId === `${invocationId}--metrics--layout-portrait`) return true;
  return new RegExp(
    `^${invocationId.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}--metrics-row-\\d+--layout-portrait$`,
    "u",
  ).test(parentId);
}

function semanticMetric(
  document: DeckSpec,
  invocationId: string,
  metricId: string,
): Record<string, PatternLiteralValue> | undefined {
  const prefix = `${invocationId}--metric-${metricId}`;
  const value = textOf(document, `${prefix}--value`);
  const label = textOf(document, `${prefix}--label`);
  if (value === undefined || label === undefined) return undefined;
  const detail = textOf(document, `${prefix}--detail`);
  const tone = toneOf(document.structure.nodes[`${prefix}--accent`]?.props.fill) ?? "primary";
  return { id: metricId, value, label, ...(detail === undefined ? {} : { detail }), tone };
}

function editFor(document: DeckSpec, invocationId: string, operation: DeckOperation): PatternSourceEdit | undefined {
  if (operation.type === "set-text") {
    const header = new RegExp(
      `^${invocationId.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}--header--(eyebrow|title|description|page)$`,
      "u",
    ).exec(operation.targetId);
    if (header) {
      const current = textOf(document, operation.targetId);
      return current === undefined ? undefined : { kind: "prop", prop: header[1]!, current, next: operation.text };
    }
    const metric = /--metric-([A-Za-z0-9][A-Za-z0-9_-]*)--(value|label|detail)$/u.exec(operation.targetId);
    if (metric) {
      const current = textOf(document, operation.targetId);
      return {
        kind: "array-item-field",
        prop: "metrics",
        itemId: metric[1]!,
        field: metric[2]!,
        current,
        next: operation.text,
      };
    }
  }
  if (operation.type === "set-props" && operation.targetId.endsWith("--accent")) {
    const match = /--metric-([A-Za-z0-9][A-Za-z0-9_-]*)--accent$/u.exec(operation.targetId);
    const next = toneOf(operation.props?.fill);
    const current = toneOf(document.structure.nodes[operation.targetId]?.props.fill);
    if (match && next && current)
      return { kind: "array-item-field", prop: "metrics", itemId: match[1]!, field: "tone", current, next };
  }
  if (operation.type === "remove-node") {
    const match = /--metric-([A-Za-z0-9][A-Za-z0-9_-]*)$/u.exec(operation.targetId);
    const current = match ? semanticMetric(document, invocationId, match[1]!) : undefined;
    if (match && current) return { kind: "array-item-remove", prop: "metrics", itemId: match[1]!, current };
  }
  if (operation.type === "insert-child" && isMetricGridInsertParent(operation.parentId, invocationId)) {
    const item = metricFromPatchNode(operation.node);
    if (item)
      return {
        kind: "array-item-insert",
        prop: "metrics",
        item,
        ...(operation.index === undefined ? {} : { index: operation.index }),
      };
  }
  return undefined;
}

export const metricGridSourceEditAdapter: PatternSourceEditAdapter = Object.freeze({
  id: "pptx-ui/metric-grid-source-edit",
  version: 1,
  component: "MetricGridSlide",
  mapPatch(document: DeckSpec, patch: DeckPatch) {
    const ids = patch.operations.map(invocationIdFor);
    const invocationId = ids[0];
    if (!invocationId || ids.some((id) => id !== invocationId)) return undefined;
    const edits = patch.operations.map((operation) => editFor(document, invocationId, operation));
    if (edits.some((edit) => edit === undefined)) return undefined;
    return { invocationId, edits: edits as PatternSourceEdit[] };
  },
});
