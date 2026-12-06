import { createBrandTheme } from "@pptx-ui/components/themes";
import type { DeckOperation, DeckSpec, DeckSpecNode } from "@pptx-ui/core";
import { ArrowDown, ArrowUp, ChevronDown, Plus, Trash2 } from "lucide-react";
import {
  useEffect,
  useRef,
  useState,
  type CSSProperties,
  type FormEvent,
  type KeyboardEvent,
  type ReactNode,
} from "react";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "../components/ui/select";
import { inspectorLayoutKicker, isPlacedNode } from "./layout-mode";
import { serializeDeckSpecSubtree } from "./nodes";
import {
  createInsertChildPatch,
  createRemoveNodePatch,
  createSetPropsPatch,
  createSetTextPatch,
  createStudioPatch,
} from "./patches";
import { ancestorIds, boundText, childrenOf, editableTextNodes, nodeById, parentIndex } from "./selectors";
import type { StudioSelection } from "./state";

const toneColors = Object.freeze({
  teal: "176B68",
  violet: "6657D9",
  sun: "C77A24",
  blue: "3F78CF",
});

// Studio owns its theme presets, as any project does (see ADR 0013).
const researchTheme = createBrandTheme({
  name: "Research Teal",
  primary: "176B68",
  accent: "6657D9",
  background: "F6F8FA",
  foreground: "142638",
  fontFamily: "Liberation Sans",
  slidePadding: 40,
});

const midnightTheme = createBrandTheme({
  name: "Midnight",
  primary: "57D6BE",
  accent: "8A7CF6",
  background: "081423",
  foreground: "F3F7FA",
  mode: "dark",
  fontFamily: "Liberation Sans",
  slidePadding: 42,
});

const violetTheme = createBrandTheme({
  name: "Violet",
  primary: "6657D9",
  accent: "176B68",
  background: "F7F5FF",
  foreground: "211B4A",
  fontFamily: "Liberation Sans",
  slidePadding: 40,
});

const themePresets = Object.freeze([
  { id: "research", label: "Research", theme: researchTheme },
  { id: "midnight", label: "Midnight", theme: midnightTheme },
  { id: "violet", label: "Violet", theme: violetTheme },
] as const);

export function editableLabel(nodeId: string): string {
  const suffix = nodeId.split("--").at(-1) ?? nodeId;
  return suffix.replaceAll("-", " ").replace(/^./u, (character) => character.toUpperCase());
}

export function metricCards(document: DeckSpec, slideId: string): readonly DeckSpecNode[] {
  return Object.values(document.structure.nodes).filter(
    (node) =>
      node.id.startsWith(`${slideId}--metric-`) &&
      node.type === "box" &&
      node.childIds.some((id) => id === `${node.id}--value`),
  );
}

export function metricCardForNode(document: DeckSpec, slideId: string, nodeId: string): DeckSpecNode | undefined {
  const candidates = new Set([nodeId, ...ancestorIds(document, nodeId)]);
  return metricCards(document, slideId).find((node) => candidates.has(node.id));
}

interface SemanticInspectorProps {
  readonly document: DeckSpec;
  readonly slide: DeckSpecNode;
  readonly selection: StudioSelection;
  readonly semanticCanvas?: boolean;
  readonly persistParentId?: string;
  readonly placementPriorStyle?: Readonly<Record<string, unknown>>;
  readonly onReturnToFlow: (nodeId: string) => void;
  readonly onSelect: (selection: StudioSelection) => void;
  readonly onPatch: (patch: ReturnType<typeof createStudioPatch>) => void;
  readonly onToast: (message: string) => void;
  readonly sourceWriteback: ReactNode;
}

function collectSlideOutline(
  document: DeckSpec,
  slide: DeckSpecNode,
): readonly { readonly node: DeckSpecNode; readonly depth: number }[] {
  const entries: { readonly node: DeckSpecNode; readonly depth: number }[] = [];
  const visit = (node: DeckSpecNode, depth: number) => {
    entries.push({ node, depth });
    for (const child of childrenOf(document, node.id)) visit(child, depth + 1);
  };
  for (const child of childrenOf(document, slide.id)) visit(child, 0);
  return entries;
}

export function SemanticInspector({
  document,
  slide,
  selection,
  semanticCanvas = true,
  placementPriorStyle,
  onReturnToFlow,
  onSelect,
  onPatch,
  onToast,
  sourceWriteback,
}: SemanticInspectorProps) {
  const root = nodeById(document, document.structure.rootId);
  const authoredTheme = root?.props.theme;
  const activeThemeName =
    typeof authoredTheme === "object" &&
    authoredTheme !== null &&
    typeof Reflect.get(authoredTheme, "name") === "string"
      ? (Reflect.get(authoredTheme, "name") as string)
      : "";
  const textNodes = editableTextNodes(document, slide.id);
  const headerNodes = textNodes.filter((node) => node.id.includes("--header--"));
  const metrics = metricCards(document, slide.id);
  const selectedMetric = selection ? metricCardForNode(document, slide.id, selection.nodeId) : undefined;
  const selectedHeaderNode = selection ? headerNodes.find((node) => node.id === selection.nodeId) : undefined;
  const metricText = new Set(metrics.flatMap((metric) => metric.childIds));
  const otherText = textNodes.filter((node) => !metricText.has(node.id) && !headerNodes.includes(node));
  const selectedText = selection ? otherText.find((node) => node.id === selection.nodeId) : undefined;
  const fields = selectedText ? [selectedText] : otherText;
  const contextualSelection =
    selectedMetric !== undefined || selectedHeaderNode !== undefined || selectedText !== undefined;
  const inspectorTitle = selectedMetric
    ? editableLabel(selectedMetric.id.replace(`${slide.id}--metric-`, ""))
    : selectedHeaderNode
      ? editableLabel(selectedHeaderNode.id)
      : selectedText
        ? editableLabel(selectedText.id)
        : "Slide";
  const visibleMetrics = selectedMetric ? [selectedMetric] : metrics;

  const patchText = (nodeId: string, text: string) =>
    onPatch(createSetTextPatch(document, nodeId, text, `Edit ${editableLabel(nodeId).toLowerCase()}`));

  const addMetric = () => {
    const source = metrics[0];
    if (!source || metrics.length >= 4) {
      onToast("Metric Grid supports two to four metrics at this content budget.");
      return;
    }
    const placement = parentIndex(document).get(source.id);
    if (!placement) return;
    const newId = `${slide.id}--metric-signal-${Date.now().toString(36)}`;
    const node = serializeDeckSpecSubtree(document, source.id, {
      rootId: newId,
      text: {
        [`${source.id}--value`]: "+12",
        [`${source.id}--label`]: "New signal",
        [`${source.id}--detail`]: "Explain why this signal matters.",
      },
    });
    onPatch(createInsertChildPatch(document, placement.parentId, node, undefined, `Add metric to ${slide.id}`));
    onSelect({ nodeId: newId, kind: "node" });
  };

  const removeMetric = (metric: DeckSpecNode) => {
    if (metrics.length <= 2) {
      onToast("Metric Grid needs at least two metrics.");
      return;
    }
    if (!window.confirm("Remove this metric? You can undo the semantic patch.")) return;
    onPatch(createRemoveNodePatch(document, metric.id, `Remove metric ${metric.id}`));
  };

  const moveMetric = (metric: DeckSpecNode, delta: -1 | 1) => {
    const placement = parentIndex(document).get(metric.id);
    if (!placement) return;
    const siblings = childrenOf(document, placement.parentId);
    const current = siblings.findIndex((node) => node.id === metric.id);
    const next = current + delta;
    if (current < 0 || next < 0 || next >= siblings.length) return;
    const serialized = serializeDeckSpecSubtree(document, metric.id);
    const operations: DeckOperation[] = [
      { type: "remove-node", targetId: metric.id },
      { type: "insert-child", parentId: placement.parentId, index: next, node: serialized },
    ];
    onPatch(createStudioPatch(document, operations, `Move metric ${metric.id} ${delta < 0 ? "earlier" : "later"}`));
  };

  const setTone = (metric: DeckSpecNode, color: string) => {
    const accent = nodeById(document, `${metric.id}--accent`);
    const value = nodeById(document, `${metric.id}--value`);
    const operations: DeckOperation[] = [];
    if (accent) operations.push({ type: "set-props", targetId: accent.id, props: { fill: color } });
    if (value) {
      const style =
        typeof value.props.style === "object" && value.props.style !== null
          ? (value.props.style as Readonly<Record<string, unknown>>)
          : {};
      operations.push({ type: "set-props", targetId: value.id, props: { style: { ...style, color } } });
    }
    if (operations.length > 0) onPatch(createStudioPatch(document, operations, `Change ${metric.id} tone`));
  };

  const selectedNode = selection?.nodeId ? nodeById(document, selection.nodeId) : undefined;
  const selectedPlaced = isPlacedNode(selectedNode);
  const kicker = inspectorLayoutKicker(document, slide.id, selection?.nodeId);
  const outlineNodes = semanticCanvas ? [] : collectSlideOutline(document, slide);

  return (
    <aside className="inspector" aria-label="Semantic selection inspector">
      <div className="inspector-header">
        <div>
          <span className="inspector-kicker">{kicker}</span>
          <h3>{inspectorTitle}</h3>
        </div>
      </div>
      <div className="inspector-body inspector-scroll">
        {!semanticCanvas && outlineNodes.length > 0 ? (
          <section className="inspector-group" aria-labelledby={`${slide.id}-outline`}>
            <span className="inspector-label" id={`${slide.id}-outline`}>
              Slide outline (view-only)
            </span>
            <ul className="space-y-0.5 text-xs" role="list">
              {outlineNodes.map(({ node, depth }) => {
                const isSelected = selection?.nodeId === node.id;
                return (
                  <li key={node.id} style={{ paddingLeft: `${depth * 10}px` }}>
                    <button
                      type="button"
                      className={`flex w-full items-center justify-between gap-2 rounded px-1.5 py-1 text-left font-mono text-[11px] ${
                        isSelected
                          ? "bg-accent text-accent-foreground font-semibold"
                          : "text-muted-foreground hover:bg-muted/60"
                      }`}
                      aria-current={isSelected ? "true" : undefined}
                      onClick={() => onSelect({ nodeId: node.id, kind: "node" })}
                    >
                      <span className="truncate">{node.id}</span>
                      <span className="shrink-0 text-[10px] opacity-70">{node.type}</span>
                    </button>
                  </li>
                );
              })}
            </ul>
          </section>
        ) : null}
        {selectedPlaced && selection?.nodeId ? (
          <section className="inspector-group">
            <button
              className="compact-action"
              type="button"
              disabled={!placementPriorStyle}
              title={
                placementPriorStyle
                  ? "Restore the style from before this node was placed."
                  : "Return to flow needs the place from this Studio session."
              }
              onClick={() => onReturnToFlow(selection.nodeId)}
            >
              Return to flow
            </button>
          </section>
        ) : null}
        {!contextualSelection ? (
          <section className="inspector-group theme-picker" aria-labelledby={`${slide.id}-theme-fields`}>
            <span className="inspector-label" id={`${slide.id}-theme-fields`}>
              Theme
            </span>
            <Select
              value={activeThemeName}
              onValueChange={(value) => {
                const preset = themePresets.find((item) => item.theme.name === value);
                if (root && preset)
                  onPatch(
                    createSetPropsPatch(document, root.id, { theme: preset.theme }, [], `Use ${preset.label} theme`),
                  );
              }}
            >
              <SelectTrigger
                aria-label="Deck theme"
                className="!h-9 w-full min-w-0 rounded-lg bg-background px-2.5 text-[10px] font-semibold shadow-none max-sm:!h-11"
              >
                <span className="theme-preview" aria-hidden="true" />
                <SelectValue />
              </SelectTrigger>
              <SelectContent align="end">
                {themePresets.map((preset) => (
                  <SelectItem key={preset.id} value={preset.theme.name} className="min-h-9 text-xs">
                    {preset.label}
                  </SelectItem>
                ))}
              </SelectContent>
            </Select>
          </section>
        ) : null}
        {!selectedMetric && !selectedText && headerNodes.length > 0 ? (
          <section className="inspector-group" aria-labelledby={`${slide.id}-header-fields`}>
            <span className="inspector-label" id={`${slide.id}-header-fields`}>
              {selectedHeaderNode ? "Text" : "Header"}
            </span>
            {headerNodes
              .filter((node) => !selectedHeaderNode || node.id === selectedHeaderNode.id)
              .map((node) => (
                <SemanticTextField
                  key={node.id}
                  nodeId={node.id}
                  label={editableLabel(node.id)}
                  value={boundText(document, node.id) ?? ""}
                  multiline={node.id.endsWith("--title") || node.id.endsWith("--description")}
                  selected={selection?.nodeId === node.id}
                  onSelect={() => onSelect({ nodeId: node.id, kind: "node" })}
                  onCommit={patchText}
                />
              ))}
          </section>
        ) : null}
        {!selectedHeaderNode && !selectedMetric && fields.length > 0 ? (
          <section className="inspector-group" aria-labelledby={`${slide.id}-text-fields`}>
            <span className="inspector-label" id={`${slide.id}-text-fields`}>
              Text
            </span>
            {fields.map((node) => (
              <SemanticTextField
                key={node.id}
                nodeId={node.id}
                label={editableLabel(node.id)}
                value={boundText(document, node.id) ?? ""}
                multiline
                selected={selection?.nodeId === node.id}
                onSelect={() => onSelect({ nodeId: node.id, kind: "node" })}
                onCommit={patchText}
              />
            ))}
          </section>
        ) : null}
        {!selectedHeaderNode && !selectedText && metrics.length > 0 ? (
          <section
            className={`inspector-group ${selectedMetric ? "metric-context" : ""}`}
            aria-labelledby={`${slide.id}-metric-fields`}
          >
            {!selectedMetric ? (
              <div className="inspector-section-heading">
                <span className="inspector-label" id={`${slide.id}-metric-fields`}>
                  Metrics
                </span>
                <strong>{metrics.length} / 4</strong>
              </div>
            ) : (
              <span className="visually-hidden" id={`${slide.id}-metric-fields`}>
                Selected metric
              </span>
            )}
            {visibleMetrics.map((metric) => {
              const index = metrics.findIndex((item) => item.id === metric.id);
              const expanded = selectedMetric ? true : index === 0;
              const metricValue = boundText(document, `${metric.id}--value`) ?? "—";
              const metricLabel = boundText(document, `${metric.id}--label`) ?? "Metric";
              return (
                <div
                  className={`metric-editor ${expanded ? "is-expanded" : ""} ${selectedMetric?.id === metric.id ? "is-selected is-contextual" : ""}`}
                  key={metric.id}
                >
                  {!selectedMetric ? (
                    <button
                      type="button"
                      className="metric-editor-select"
                      onClick={() => onSelect({ nodeId: metric.id, kind: "node" })}
                      aria-expanded={expanded}
                      aria-pressed={false}
                    >
                      <span>Metric {index + 1}</span>
                      <span className="metric-editor-summary">
                        <strong>{metricValue}</strong>
                        <small>{metricLabel}</small>
                      </span>
                      <ChevronDown aria-hidden="true" />
                    </button>
                  ) : null}
                  {expanded ? (
                    <>
                      {(["value", "label", "detail"] as const).map((field) => {
                        const nodeId = `${metric.id}--${field}`;
                        const value = boundText(document, nodeId);
                        return value === undefined ? null : (
                          <SemanticTextField
                            key={nodeId}
                            nodeId={nodeId}
                            label={editableLabel(nodeId)}
                            value={value}
                            multiline={field === "detail"}
                            selected={selection?.nodeId === nodeId}
                            onSelect={() => onSelect({ nodeId, kind: "node" })}
                            onCommit={patchText}
                          />
                        );
                      })}
                      <div className="metric-editor-actions">
                        <button
                          className="icon-button"
                          type="button"
                          onClick={() => moveMetric(metric, -1)}
                          disabled={index === 0}
                          aria-label={`Move metric ${index + 1} earlier`}
                        >
                          <ArrowUp aria-hidden="true" />
                        </button>
                        <button
                          className="icon-button"
                          type="button"
                          onClick={() => moveMetric(metric, 1)}
                          disabled={index === metrics.length - 1}
                          aria-label={`Move metric ${index + 1} later`}
                        >
                          <ArrowDown aria-hidden="true" />
                        </button>
                        <div className="metric-tones" aria-label={`Metric ${index + 1} tone`}>
                          {Object.entries(toneColors).map(([name, color]) => (
                            <button
                              key={name}
                              className="swatch"
                              type="button"
                              style={{ "--swatch": `#${color}` } as CSSProperties}
                              onClick={() => setTone(metric, color)}
                              aria-label={`Set ${name} tone`}
                            />
                          ))}
                        </div>
                        <button
                          className="icon-button destructive-icon"
                          type="button"
                          onClick={() => removeMetric(metric)}
                          disabled={metrics.length <= 2}
                          aria-label={`Remove metric ${index + 1}`}
                        >
                          <Trash2 aria-hidden="true" />
                        </button>
                      </div>
                    </>
                  ) : null}
                </div>
              );
            })}
          </section>
        ) : null}
        {!contextualSelection && metrics.length > 0 ? (
          <button className="compact-action" type="button" onClick={addMetric} disabled={metrics.length >= 4}>
            <Plus aria-hidden="true" /> Add metric
          </button>
        ) : null}
        {!selectedMetric ? sourceWriteback : null}
      </div>
    </aside>
  );
}

function SemanticTextField({
  label,
  multiline,
  nodeId,
  onCommit,
  onSelect,
  selected,
  value,
}: {
  readonly label: string;
  readonly multiline: boolean;
  readonly nodeId: string;
  readonly onCommit: (nodeId: string, text: string) => void;
  readonly onSelect: () => void;
  readonly selected: boolean;
  readonly value: string;
}) {
  const [draft, setDraft] = useState(value);
  const committed = useRef(value);
  useEffect(() => {
    setDraft(value);
    committed.current = value;
  }, [value]);
  const commit = () => {
    const next = draft.replaceAll("\r\n", "\n").trim();
    if (next === committed.current) return;
    committed.current = next;
    onCommit(nodeId, next);
  };
  const onSubmit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    commit();
  };
  const onKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    if ((event.metaKey || event.ctrlKey) && event.key === "Enter") {
      event.preventDefault();
      event.currentTarget.form?.requestSubmit();
      event.currentTarget.blur();
    }
  };
  const inputId = `field-${nodeId}`;
  return (
    <form className={`semantic-field ${selected ? "is-selected" : ""}`} onSubmit={onSubmit}>
      <label htmlFor={inputId}>{label}</label>
      {multiline ? (
        <textarea
          id={inputId}
          className="field-input field-textarea"
          rows={label === "Title" ? 3 : 2}
          value={draft}
          onChange={(event) => setDraft(event.currentTarget.value)}
          onFocus={onSelect}
          onBlur={commit}
          onKeyDown={onKeyDown}
          spellCheck="true"
        />
      ) : (
        <input
          id={inputId}
          className="field-input"
          type="text"
          value={draft}
          onChange={(event) => setDraft(event.currentTarget.value)}
          onFocus={onSelect}
          onBlur={commit}
          spellCheck="false"
          autoComplete="off"
          data-1p-ignore
        />
      )}
    </form>
  );
}
