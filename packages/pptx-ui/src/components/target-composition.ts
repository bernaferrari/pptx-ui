import {
  DECK_PATCH_SCHEMA_VERSION,
  PPTX_UI_ELEMENT,
  applyDeckPatch,
  fromDeckSpec,
  serializeRawElement,
  type BaseStyle,
  type DeckOperation,
  type DeckPatch,
  type DeckSpec,
  type DeckSpecNode,
  type Diagnostic,
  type RawChild,
  type RawElement,
  type TextStyle,
} from "@pptx-ui/core";
import { type StudioTarget } from "@pptx-ui/core/studio";
import { Column, Row } from "@pptx-ui/core/jsx";

export interface PresentationTargetDescriptor {
  readonly id: StudioTarget;
  readonly width: number;
  readonly height: number;
  readonly label: string;
}

export interface PresentationPatternMetadata {
  readonly id: string;
  readonly version: number;
  readonly supportedTargets: readonly StudioTarget[];
}

export interface TargetCompositionResult {
  readonly sourceRevision: string;
  readonly compiledDocument: DeckSpec;
  readonly targetPatch: DeckPatch;
  readonly diagnostics: readonly Diagnostic[];
}

export const presentationTargets: Readonly<Record<StudioTarget, PresentationTargetDescriptor>> = Object.freeze({
  wide: Object.freeze({ id: "wide", width: 960, height: 540, label: "Wide (16:9)" }),
  standard: Object.freeze({ id: "standard", width: 720, height: 540, label: "Standard (4:3)" }),
  portrait: Object.freeze({ id: "portrait", width: 540, height: 960, label: "Portrait" }),
});

export const metricGridPattern: PresentationPatternMetadata = Object.freeze({
  id: "metric-grid",
  version: 1,
  supportedTargets: Object.freeze(["wide", "standard", "portrait"] satisfies StudioTarget[]),
});

const patternRolePrefix = "pptx-ui.pattern/";

export function patternRole(metadata: Pick<PresentationPatternMetadata, "id" | "version">): string {
  return `${patternRolePrefix}${metadata.id}@${metadata.version}`;
}

export function isTargetLayoutId(id: string): boolean {
  return /--layout-(?:wide|standard|portrait)$/u.test(id);
}

function isRawElement(value: RawChild): value is RawElement {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as RawElement).$$typeof === PPTX_UI_ELEMENT
  );
}

function explicitId(element: RawElement): string | undefined {
  const id = (element.props as { id?: unknown }).id;
  return typeof id === "string" && id.length > 0 ? id : undefined;
}

function findElement(root: RawElement, id: string): RawElement | undefined {
  if (explicitId(root) === id) return root;
  for (const child of root.children) {
    if (!isRawElement(child)) continue;
    const found = findElement(child, id);
    if (found) return found;
  }
  return undefined;
}

function cloneElement(
  element: RawElement,
  options: { readonly props?: Readonly<Record<string, unknown>>; readonly children?: readonly RawChild[] } = {},
): RawElement {
  return Object.freeze({
    $$typeof: PPTX_UI_ELEMENT,
    type: element.type,
    props: Object.freeze(options.props ?? element.props),
    children: Object.freeze(options.children ?? element.children),
    ...(element.key === undefined ? {} : { key: element.key }),
    ...(element.source === undefined ? {} : { source: element.source }),
  });
}

const authoredAbsoluteKeys = [
  "position",
  "left",
  "top",
  "right",
  "bottom",
  "width",
  "height",
  "flexGrow",
  "flexShrink",
  "flexBasis",
  "allowOverlap",
  "allowOutside",
] as const;

function authoredAbsoluteGeometry(style: BaseStyle | undefined): BaseStyle {
  if (style?.position !== "absolute") return {};
  const preserved: Record<string, unknown> = {};
  for (const key of authoredAbsoluteKeys) {
    const value = style[key];
    if (value !== undefined) preserved[key] = value;
  }
  return preserved;
}

function mergeStyle(element: RawElement, style: BaseStyle): RawElement {
  const current = element.props as Readonly<Record<string, unknown>> & { readonly style?: BaseStyle };
  return cloneElement(element, {
    props: {
      ...current,
      style: { ...current.style, ...style, ...authoredAbsoluteGeometry(current.style) },
    },
  });
}

interface MetricStyles {
  readonly card: BaseStyle;
  readonly accent: BaseStyle;
  readonly value: TextStyle;
  readonly label: TextStyle;
  readonly detail: TextStyle;
}

function styleMetricCard(card: RawElement, styles: MetricStyles): RawElement {
  const cardId = explicitId(card);
  if (!cardId) throw new Error("MetricGrid target composition requires explicit metric card ids.");
  const leafStyles = new Map<string, BaseStyle>([
    [`${cardId}--accent`, styles.accent],
    [`${cardId}--value`, styles.value],
    [`${cardId}--label`, styles.label],
    [`${cardId}--detail`, styles.detail],
  ]);

  function visit(element: RawElement): RawElement {
    const id = explicitId(element);
    const children = element.children.map((child) => (isRawElement(child) ? visit(child) : child));
    const withChildren = cloneElement(element, { children });
    const style = id === undefined ? undefined : leafStyles.get(id);
    return style === undefined ? withChildren : mergeStyle(withChildren, style);
  }

  return mergeStyle(visit(card), styles.card);
}

const wideMetricStyles = Object.freeze({
  card: { flexGrow: 1, flexBasis: 0, height: "100%", padding: 22, gap: 10 },
  accent: { width: 36, height: 5 },
  value: { height: 56, fontSize: 40, minFontSize: 30 },
  label: { height: 46, fontSize: 18, minFontSize: 16 },
  detail: { margin: 0, height: 54, fontSize: 13, minFontSize: 12 },
} satisfies MetricStyles);

const standardMetricStyles = Object.freeze({
  card: { flexGrow: 1, flexBasis: 0, height: "100%", padding: 10, gap: 5 },
  accent: { width: 28, height: 4 },
  value: { height: 38, fontSize: 30, minFontSize: 30 },
  label: { height: 34, fontSize: 16, minFontSize: 16 },
  detail: { margin: 0, height: 36, fontSize: 12, minFontSize: 12 },
} satisfies MetricStyles);

const portraitMetricStyles = Object.freeze({
  card: { flexGrow: 1, flexBasis: 0, height: "100%", padding: 20, gap: 16 },
  accent: { width: 34, height: 5 },
  value: { height: 54, fontSize: 38, minFontSize: 30 },
  label: { height: 48, fontSize: 18, minFontSize: 16 },
  detail: { margin: 0, height: 58, fontSize: 13, minFontSize: 12 },
} satisfies MetricStyles);

function metricCards(wrapper: RawElement, styles: MetricStyles): RawElement[] {
  const cards = wrapper.children.filter(isRawElement).map((child) => styleMetricCard(child, styles));
  if (cards.length < 2 || cards.length > 4) {
    throw new Error(`MetricGrid target composition supports 2–4 metrics; received ${cards.length}.`);
  }
  return cards;
}

function rowsOfCards(
  slideId: string,
  target: StudioTarget,
  cards: readonly RawElement[],
  columns: number,
): RawElement[] {
  const rows: RawElement[] = [];
  for (let index = 0; index < cards.length; index += columns) {
    rows.push(
      Row({
        id: `${slideId}--metrics-row-${Math.floor(index / columns) + 1}--layout-${target}`,
        style: { flexGrow: 1, flexBasis: 0, minHeight: 0, columnGap: target === "standard" ? 12 : 14 },
        children: cards.slice(index, index + columns),
      }),
    );
  }
  return rows;
}

function buildWideMetricGrid(slideId: string, sourceWrapper: RawElement): RawElement {
  return Row({
    id: `${slideId}--metrics--layout-wide`,
    role: patternRole(metricGridPattern),
    style: { flexGrow: 1, minHeight: 0, columnGap: 16 },
    children: metricCards(sourceWrapper, wideMetricStyles),
  });
}

function buildStandardMetricGrid(slideId: string, sourceWrapper: RawElement): RawElement {
  const cards = metricCards(sourceWrapper, standardMetricStyles);
  return Column({
    id: `${slideId}--metrics--layout-standard`,
    role: patternRole(metricGridPattern),
    style: { flexGrow: 1, minHeight: 0, rowGap: 12 },
    children: rowsOfCards(slideId, "standard", cards, 2),
  });
}

function buildPortraitMetricGrid(slideId: string, sourceWrapper: RawElement): RawElement {
  const cards = metricCards(sourceWrapper, portraitMetricStyles);
  const columns = cards.length <= 2 ? 1 : 2;
  return Column({
    id: `${slideId}--metrics--layout-portrait`,
    role: patternRole(metricGridPattern),
    style: { flexGrow: 1, minHeight: 0, rowGap: 14 },
    children: rowsOfCards(slideId, "portrait", cards, columns),
  });
}

type MetricGridBuilder = (slideId: string, sourceWrapper: RawElement) => RawElement;

const metricGridBuilders: Readonly<Record<StudioTarget, MetricGridBuilder>> = Object.freeze({
  wide: buildWideMetricGrid,
  standard: buildStandardMetricGrid,
  portrait: buildPortraitMetricGrid,
});

const slideStyles: Readonly<Record<StudioTarget, BaseStyle>> = Object.freeze({
  wide: { padding: 40, gap: 22 },
  standard: { padding: 34, gap: 16 },
  portrait: { padding: 36, gap: 20 },
});

function slideStyleForTarget(slide: DeckSpecNode, target: StudioTarget): BaseStyle {
  const authoredStyle =
    typeof slide.props.style === "object" && slide.props.style !== null
      ? (slide.props.style as Readonly<Record<string, unknown>>)
      : {};
  const authoredGap = typeof authoredStyle.gap === "number" ? authoredStyle.gap : 22;
  const targetDefault = slideStyles[target];
  const targetGap = typeof targetDefault.gap === "number" ? targetDefault.gap : 22;
  // Gap is authored once against the wide composition, then proportionally
  // adapted for each target instead of becoming an arbitrary per-target offset.
  const responsiveGap = Math.max(8, Math.min(48, Math.round((authoredGap / 22) * targetGap)));
  return { ...targetDefault, gap: responsiveGap };
}

const headerStyles: Readonly<Record<StudioTarget, BaseStyle>> = Object.freeze({
  wide: { height: 110, gap: 8, flexShrink: 0 },
  standard: { height: 110, gap: 8, flexShrink: 0 },
  portrait: { height: 180, gap: 8, flexShrink: 0 },
});

const headerTitleStyles: Readonly<Record<StudioTarget, TextStyle>> = Object.freeze({
  wide: { height: 46, maxLines: 2, minFontSize: 24 },
  standard: { height: 46, maxLines: 2, minFontSize: 24 },
  portrait: { height: 80, maxLines: 3, minFontSize: 24 },
});

const headerDescriptionStyles: Readonly<Record<StudioTarget, TextStyle>> = Object.freeze({
  wide: { height: 30, maxLines: 2, minFontSize: 13 },
  standard: { height: 30, maxLines: 2, minFontSize: 13 },
  portrait: { height: 56, maxLines: 3, minFontSize: 13 },
});

const footerRightWidths: Readonly<Record<StudioTarget, number>> = Object.freeze({
  wide: 420,
  standard: 310,
  portrait: 300,
});

function styleProps(node: DeckSpecNode, style: BaseStyle): Readonly<Record<string, unknown>> {
  const current = node.props.style;
  const currentStyle =
    typeof current === "object" && current !== null && !Array.isArray(current) ? (current as BaseStyle) : {};
  return { style: { ...currentStyle, ...style, ...authoredAbsoluteGeometry(currentStyle) } };
}

function parentIndex(source: DeckSpec): ReadonlyMap<string, { readonly parentId: string; readonly index: number }> {
  const result = new Map<string, { readonly parentId: string; readonly index: number }>();
  for (const node of Object.values(source.structure.nodes)) {
    node.childIds.forEach((childId, index) => result.set(childId, { parentId: node.id, index }));
  }
  return result;
}

function enclosingSlide(
  source: DeckSpec,
  parents: ReadonlyMap<string, { readonly parentId: string }>,
  nodeId: string,
): DeckSpecNode | undefined {
  let currentId: string | undefined = nodeId;
  while (currentId !== undefined) {
    const current = source.structure.nodes[currentId];
    if (!current) return undefined;
    if (current.type === "slide") return current;
    currentId = parents.get(currentId)?.parentId;
  }
  return undefined;
}

function markerOf(node: DeckSpecNode): string | undefined {
  const role = node.props.role;
  return typeof role === "string" && role.startsWith(patternRolePrefix) ? role : undefined;
}

function unsupportedPatternDiagnostic(node: DeckSpecNode, marker: string): Diagnostic {
  return {
    code: "UNSUPPORTED_TARGET_PATTERN",
    severity: "error",
    message: `Target composition has no registered adapter for ${marker}.`,
    nodeId: node.id,
    element: "Box",
    suggestion: "Register a versioned pattern adapter before compiling this document for another target.",
  };
}

function withPreservedProvenance(document: DeckSpec, source: DeckSpec): DeckSpec {
  return Object.freeze({
    ...document,
    provenance: Object.freeze({
      revision: document.provenance.revision,
      ...(source.provenance.source === undefined ? {} : { source: source.provenance.source }),
    }),
  });
}

/**
 * Derives a target-specific compile document without modifying the canonical
 * DeckSpec. The returned patch is revision-checked and must never enter editor
 * undo history.
 */
export function composeDocumentForTarget(source: DeckSpec, target: StudioTarget): TargetCompositionResult {
  const sourceRevision = source.provenance.revision;
  const root = fromDeckSpec(source);
  const parents = parentIndex(source);
  const patternNodes = Object.values(source.structure.nodes).filter((node) => markerOf(node) !== undefined);
  const diagnostics: Diagnostic[] = [];

  for (const node of patternNodes) {
    const marker = markerOf(node);
    if (marker !== patternRole(metricGridPattern))
      diagnostics.push(unsupportedPatternDiagnostic(node, marker ?? "unknown pattern"));
  }

  const operations: DeckOperation[] = [];
  if (diagnostics.length === 0) {
    operations.push({
      type: "set-props",
      targetId: source.structure.rootId,
      props: { layout: target === "portrait" ? { width: 540, height: 960 } : target },
    });

    for (const node of Object.values(source.structure.nodes)) {
      if (node.type === "box" && node.id.endsWith("--header")) {
        operations.push({ type: "set-props", targetId: node.id, props: styleProps(node, headerStyles[target]) });
      } else if (node.type === "text" && node.id.endsWith("--header--title")) {
        operations.push({ type: "set-props", targetId: node.id, props: styleProps(node, headerTitleStyles[target]) });
      } else if (node.type === "text" && node.id.endsWith("--header--description")) {
        operations.push({
          type: "set-props",
          targetId: node.id,
          props: styleProps(node, headerDescriptionStyles[target]),
        });
      } else if (node.type === "text" && node.id.endsWith("--footer--right")) {
        operations.push({
          type: "set-props",
          targetId: node.id,
          props: styleProps(node, { width: footerRightWidths[target] }),
        });
      }
    }

    for (const patternNode of patternNodes) {
      const slide = enclosingSlide(source, parents, patternNode.id);
      const placement = parents.get(patternNode.id);
      const sourceWrapper = findElement(root, patternNode.id);
      if (!slide || !placement || !sourceWrapper || placement.parentId !== slide.id) {
        diagnostics.push(
          unsupportedPatternDiagnostic(patternNode, markerOf(patternNode) ?? "invalid pattern placement"),
        );
        continue;
      }

      operations.push({
        type: "set-props",
        targetId: slide.id,
        props: styleProps(slide, slideStyleForTarget(slide, target)),
      });
      operations.push({ type: "remove-node", targetId: patternNode.id });
      operations.push({
        type: "insert-child",
        parentId: slide.id,
        index: placement.index,
        node: serializeRawElement(metricGridBuilders[target](slide.id, sourceWrapper)),
      });
    }
  }

  const targetPatch: DeckPatch = Object.freeze({
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: `studio-target:${target}:${sourceRevision}`,
    baseRevision: sourceRevision,
    actor: "pptx-ui/components",
    reason: `Derive ${target} presentation layout for compilation.`,
    operations: Object.freeze(operations),
  });

  if (diagnostics.length > 0) {
    return Object.freeze({
      sourceRevision,
      compiledDocument: source,
      targetPatch,
      diagnostics: Object.freeze(diagnostics),
    });
  }

  const applied = applyDeckPatch(source, targetPatch);
  return Object.freeze({
    sourceRevision,
    compiledDocument: withPreservedProvenance(applied.document, source),
    targetPatch,
    diagnostics: Object.freeze([]),
  });
}
