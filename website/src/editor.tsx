import { composeDocumentForTarget, presentationTargets } from "@pptx-ui/components";
import { studioStarterDeckSpec } from "@pptx-ui/components/studio-starter";
import { createBrandTheme } from "@pptx-ui/components/themes";
import {
  applyDeckPatch,
  type DeckPatch,
  type DeckOperation,
  type DeckSpec,
  type DeckSpecNode,
  type SourceMapSpec,
} from "@pptx-ui/core";
import {
  createStudioMetricsRecorder,
  type StudioArtifactDescriptor,
  type StudioArtifactKind,
  type StudioTemplateInspectSuccess,
  type StudioMetricsSink,
  type StudioTarget,
} from "@pptx-ui/core/studio";
import {
  ArrowDown,
  ArrowUp,
  ChevronDown,
  Copy,
  FileJson2,
  FileStack,
  FileUp,
  MoreHorizontal,
  Plus,
  Redo2,
  ShieldCheck,
  Trash2,
  Undo2,
} from "lucide-react";
import {
  lazy,
  Suspense,
  type CSSProperties,
  type FormEvent,
  type KeyboardEvent,
  type ReactNode,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { createRuntimeStudioClient, type StudioClient } from "./studio/client";
import { ArtifactMenu } from "./studio/ArtifactMenu";
import { artifactLabels, downloadStudioArtifact } from "./studio/artifacts";
import { useStudioController } from "./studio/controller";
import { inspectDeckSpecFile, importDraftName, type DeckSpecImportSummary } from "./studio/deckspec-import";
import { useStudioDraftController } from "./studio/draft-controller";
import { DraftConflictBanner, DraftMenu } from "./studio/DraftMenu";
import type { StudioDraftRepository } from "./studio/drafts";
import { ImportDeckSpecDialog } from "./studio/ImportDeckSpecDialog";
import { serializeDeckSpecSubtree } from "./studio/nodes";
import {
  clampSectionGap,
  collectOverlayRects,
  frameOverflowsTarget,
  installStudioPreviewOverlay,
  isDurableMetricGridLayoutId,
  overlayRectAsFrame,
  survivesCompose,
  type MeasureKind,
  type OverlayNodeStyle,
  type OverlayRect,
} from "./studio/canvas-overlay";
import { dismissFlowBanner, flowBannerDismissed, semanticCanvasEnabled } from "./studio/flags";
import { inspectorLayoutKicker, isPlacedNode, nodeStylePosition } from "./studio/layout-mode";
import {
  createInsertChildPatch,
  createRemoveNodePatch,
  createReorderPatch,
  createReturnToFlowPatch,
  createSetPropsPatch,
  createSetTextPatch,
  createStudioPatch,
} from "./studio/patches";
import {
  ancestorIds,
  boundText,
  childrenOf,
  editableTextNodes,
  enclosingSlide,
  nodeById,
  parentIndex,
  slides,
} from "./studio/selectors";
import { SourceWritebackPanel, type PendingSourceEdit } from "./studio/SourceWritebackPanel";
import type { StudioCompileState, StudioSelection } from "./studio/state";
import { TemplateBridgeDialog } from "./studio/TemplateBridgeDialog";
import { cn } from "./lib/utils";
import { Tabs, TabsList, TabsTrigger } from "./components/ui/tabs";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "./components/ui/select";

const CodePanel = lazy(() => import("./studio/CodePanel"));
const ProofPanel = lazy(() => import("./studio/ProofPanel"));
const productVersion = "0.0.0-alpha.3";
const SRC_DOC_HOLD_MS = 1500;
const menuItemClass =
  "grid min-h-12 w-full grid-cols-[25px_minmax(0,1fr)] items-center gap-2 rounded-lg border-0 bg-transparent px-2 py-1.5 text-left text-muted-foreground transition-colors duration-150 hover:bg-muted focus-visible:bg-muted disabled:pointer-events-none disabled:opacity-45 [&>svg]:size-4 [&>svg]:justify-self-center [&>span]:grid [&>span]:gap-0.5 [&_strong]:text-[10px] [&_strong]:text-foreground [&_small]:text-[8px] [&_small]:font-medium [&_small]:text-muted-foreground";

interface LayoutSnapshotNode {
  readonly id: string;
  readonly frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
  readonly children?: readonly LayoutSnapshotNode[];
}

interface LayoutSnapshotSlide {
  readonly id: string;
  readonly nodes: readonly LayoutSnapshotNode[];
}

interface LayoutSnapshot {
  readonly slides?: readonly LayoutSnapshotSlide[];
}

function walkLayoutNodes(
  nodes: readonly LayoutSnapshotNode[] | undefined,
  visit: (node: LayoutSnapshotNode) => void,
): void {
  for (const node of nodes ?? []) {
    visit(node);
    walkLayoutNodes(node.children, visit);
  }
}

function overflowingPlacedIdsFromLayout(
  document: DeckSpec,
  snapshot: LayoutSnapshot,
  target: StudioTarget,
): readonly string[] {
  const size = presentationTargets[target];
  const overflowing: string[] = [];
  for (const slide of snapshot.slides ?? []) {
    walkLayoutNodes(slide.nodes, (node) => {
      if (!isPlacedNode(nodeById(document, node.id))) return;
      if (frameOverflowsTarget(node.frame, size)) overflowing.push(node.id);
    });
  }
  return overflowing;
}

function overflowingPlacedIdsFromOverlay(
  document: DeckSpec,
  rects: readonly OverlayRect[],
  slide: Pick<OverlayRect, "width" | "height">,
): readonly string[] {
  return rects.flatMap((rect) => {
    if (!isPlacedNode(nodeById(document, rect.id))) return [];
    return frameOverflowsTarget(overlayRectAsFrame(rect), slide) ? [rect.id] : [];
  });
}

type Mode = "edit" | "code" | "proof";
type ImportNotice = Readonly<{ kind: "success" | "info" | "error"; message: string }>;

const targets: Readonly<Record<StudioTarget, { readonly label: string; readonly ratio: string }>> = Object.freeze({
  wide: { label: "Wide", ratio: "16:9" },
  standard: { label: "Standard", ratio: "4:3" },
  portrait: { label: "Portrait", ratio: "9:16" },
});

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

function compileLabel(compile: StudioCompileState): string {
  switch (compile.status) {
    case "unavailable":
      return "Local compiler offline";
    case "idle":
      return "Waiting for compiler";
    case "queued":
      return "Updating preview…";
    case "running":
      return "Updating preview…";
    case "ready":
      return "Verified";
    case "stale":
      return "Updating preview…";
    case "failed":
      return compile.failure.message;
    case "network-error":
      return compile.message;
  }
}

function artifact(
  run: { readonly artifacts: readonly StudioArtifactDescriptor[] } | undefined,
  kind: StudioArtifactDescriptor["kind"],
): StudioArtifactDescriptor | undefined {
  return run?.artifacts.find((item) => item.kind === kind);
}

function readBlobText(blob: Blob): Promise<string> {
  const text = Reflect.get(blob, "text");
  if (typeof text === "function") return Promise.resolve(text.call(blob) as Promise<string>);
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => resolve(String(reader.result ?? "")), { once: true });
    reader.addEventListener(
      "error",
      () => reject(reader.error ?? new Error("The HTML preview artifact could not be read.")),
      { once: true },
    );
    reader.readAsText(blob);
  });
}

function inertPreviewHtml(html: string): string {
  // The downloadable HTML keeps its optional viewer controls. The embedded
  // Studio preview is deliberately inert, so omit scripts before srcDoc rather
  // than asking the sandbox to reject them noisily on every compile.
  return html
    .replace(/<script\b[^>]*>[\s\S]*?<\/script\s*>/giu, "")
    .replace(/\s+on[a-z][a-z0-9_-]*\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/giu, "");
}

function usePreviewHtml(
  client: StudioClient | undefined,
  descriptor: StudioArtifactDescriptor | undefined,
): {
  readonly html?: string;
  readonly error?: string;
  readonly loadedDescriptor?: StudioArtifactDescriptor;
  readonly refreshing: boolean;
} {
  const [state, setState] = useState<{
    readonly html?: string;
    readonly error?: string;
    readonly loadedDescriptor?: StudioArtifactDescriptor;
    readonly refreshing: boolean;
  }>({ refreshing: false });
  useEffect(() => {
    if (!client || !descriptor) {
      setState({ refreshing: false });
      return;
    }
    const controller = new AbortController();
    setState((previous) =>
      previous.html === undefined
        ? { refreshing: true }
        : {
            html: previous.html,
            ...(previous.loadedDescriptor === undefined ? {} : { loadedDescriptor: previous.loadedDescriptor }),
            refreshing: true,
          },
    );
    void client
      .artifact(descriptor, { signal: controller.signal })
      .then(readBlobText)
      .then((html) => {
        if (controller.signal.aborted) return;
        const normalized = html.trimStart().toLowerCase();
        if (!normalized.startsWith("<!doctype html") && !normalized.startsWith("<html")) {
          throw new Error("The compiler returned an invalid HTML preview artifact.");
        }
        setState({ html: inertPreviewHtml(html), loadedDescriptor: descriptor, refreshing: false });
      })
      .catch((error: unknown) => {
        if (controller.signal.aborted) return;
        const message = error instanceof Error ? error.message : "Preview artifact could not be loaded.";
        setState((previous) =>
          previous.html === undefined
            ? { error: message, refreshing: false }
            : {
                html: previous.html,
                error: message,
                ...(previous.loadedDescriptor === undefined ? {} : { loadedDescriptor: previous.loadedDescriptor }),
                refreshing: false,
              },
        );
      });
    return () => {
      controller.abort();
    };
  }, [client, descriptor]);
  return state;
}

function editableLabel(nodeId: string): string {
  const suffix = nodeId.split("--").at(-1) ?? nodeId;
  return suffix.replaceAll("-", " ").replace(/^./u, (character) => character.toUpperCase());
}

function isPrimaryEditableText(node: DeckSpecNode): boolean {
  return (
    /--header--(?:eyebrow|title|description)$/u.test(node.id) ||
    /--metric-[A-Za-z0-9_-]+--(?:value|label|detail)$/u.test(node.id)
  );
}

function metricCards(document: DeckSpec, slideId: string): readonly DeckSpecNode[] {
  return Object.values(document.structure.nodes).filter(
    (node) =>
      node.id.startsWith(`${slideId}--metric-`) &&
      node.type === "box" &&
      node.childIds.some((id) => id === `${node.id}--value`),
  );
}

function metricCardForNode(document: DeckSpec, slideId: string, nodeId: string): DeckSpecNode | undefined {
  const candidates = new Set([nodeId, ...ancestorIds(document, nodeId)]);
  return metricCards(document, slideId).find((node) => candidates.has(node.id));
}

export function persistParentIndex(document: DeckSpec, target: StudioTarget) {
  try {
    return parentIndex(composeDocumentForTarget(document, target).compiledDocument);
  } catch {
    return parentIndex(document);
  }
}

export interface EditorStudioProps {
  readonly onToast: (message: string) => void;
  readonly initialDocument?: DeckSpec;
  readonly client?: StudioClient;
  readonly compileDelayMs?: number;
  readonly draftRepository?: StudioDraftRepository;
  readonly autosaveDelayMs?: number;
  /** Disabled by default. Hosts must explicitly provide an enabled, content-free sink. */
  readonly metricsSink?: StudioMetricsSink;
  /** Portable sidecar produced from the same source revision as initialDocument. */
  readonly sourceMap?: SourceMapSpec;
}

export function EditorStudio({
  autosaveDelayMs,
  onToast,
  initialDocument = studioStarterDeckSpec,
  client,
  compileDelayMs,
  draftRepository,
  metricsSink,
  sourceMap,
}: EditorStudioProps) {
  const runtimeClient = useMemo(() => createRuntimeStudioClient(), []);
  const activeClient = client ?? runtimeClient;
  const recordMetric = useMemo(() => createStudioMetricsRecorder(metricsSink), [metricsSink]);
  const emitMetric = useCallback(
    (event: Parameters<typeof recordMetric>[0]) => {
      // Measurement is optional and must never become an authoring dependency.
      void recordMetric(event).catch(() => undefined);
    },
    [recordMetric],
  );
  const { state, applyPatch, openDocument, redo, select, setTarget, undo } = useStudioController(initialDocument, {
    ...(activeClient === undefined ? {} : { client: activeClient }),
    ...(compileDelayMs === undefined ? {} : { compileDelayMs }),
  });
  const [mode, setMode] = useState<Mode>("edit");
  const [downloading, setDownloading] = useState<StudioArtifactKind>();
  const [importing, setImporting] = useState(false);
  const [inspectingTemplate, setInspectingTemplate] = useState(false);
  const [pendingTemplate, setPendingTemplate] =
    useState<Readonly<{ inspection: StudioTemplateInspectSuccess; fileName: string }>>();
  const [inspectingDeckSpec, setInspectingDeckSpec] = useState(false);
  const [pendingDeckSpec, setPendingDeckSpec] =
    useState<Readonly<{ summary: DeckSpecImportSummary; diagnosticCount?: number }>>();
  const [importNotice, setImportNotice] = useState<ImportNotice>();
  const [pendingSourceEdit, setPendingSourceEdit] = useState<PendingSourceEdit>();
  const [targetTransitioning, setTargetTransitioning] = useState(false);
  const [displayTarget, setDisplayTarget] = useState<StudioTarget>(state.target);
  const [targetStatus, setTargetStatus] = useState<string>();
  const [flowBannerOpen, setFlowBannerOpen] = useState(() => semanticCanvasEnabled() && !flowBannerDismissed());
  const [placedOverflow, setPlacedOverflow] = useState<readonly string[]>([]);
  const [overlayScan, setOverlayScan] = useState<{
    readonly rects: readonly OverlayRect[];
    readonly slide: Pick<OverlayRect, "width" | "height">;
  }>();
  const [layoutSnapshot, setLayoutSnapshot] = useState<LayoutSnapshot>();
  const previousTarget = useRef<StudioTarget>(state.target);
  const overflowSession = useRef<{ target: StudioTarget; readySeen: boolean; dismissed: Set<string> }>({
    target: state.target,
    readySeen: false,
    dismissed: new Set(),
  });
  const canvasEnabled = semanticCanvasEnabled();
  const [slideActionsOpen, setSlideActionsOpen] = useState(false);
  const [openMenuOpen, setOpenMenuOpen] = useState(false);
  const importInput = useRef<HTMLInputElement>(null);
  const templateInput = useRef<HTMLInputElement>(null);
  const deckSpecInput = useRef<HTMLInputElement>(null);
  const openMenuTrigger = useRef<HTMLButtonElement>(null);
  const openMenu = useRef<HTMLDivElement>(null);
  const slideActionsButton = useRef<HTMLButtonElement>(null);
  const slideActionsMenu = useRef<HTMLDivElement>(null);
  const targetTransitionFrame = useRef<number | undefined>(undefined);
  const firstPatchRecorded = useRef(false);
  const lastCompileMetric = useRef<string | undefined>(undefined);
  const draftController = useStudioDraftController({
    document: state.document,
    target: state.target,
    hasLocalHistory: state.undo.length > 0 || state.redo.length > 0,
    openDocument,
    ...(draftRepository === undefined ? {} : { repository: draftRepository }),
    ...(autosaveDelayMs === undefined ? {} : { autosaveDelayMs }),
  });
  const deckSlides = useMemo(() => slides(state.document), [state.document]);
  const selectedSlide = useMemo(() => {
    if (state.selection) {
      const selected = enclosingSlide(state.document, state.selection.nodeId);
      if (selected) return selected;
    }
    return deckSlides[0]?.node;
  }, [deckSlides, state.document, state.selection]);
  const htmlArtifact = artifact(state.currentRun, "html");
  const preview = usePreviewHtml(activeClient, htmlArtifact);
  const readyRun =
    state.compile.status === "ready" &&
    state.compile.run.sourceRevision === state.document.provenance.revision &&
    state.compile.run.target === state.target
      ? state.compile.run
      : undefined;
  const targetPreviewReady = Boolean(
    targetTransitioning && readyRun && htmlArtifact && preview.loadedDescriptor === htmlArtifact && !preview.refreshing,
  );

  useEffect(() => {
    if (!targetTransitioning) return;
    if (
      state.compile.status === "failed" ||
      state.compile.status === "network-error" ||
      state.compile.status === "unavailable"
    ) {
      setDisplayTarget(state.target);
      setTargetTransitioning(false);
      setTargetStatus(
        `${targets[state.target].label} ${targets[state.target].ratio} failed — last ${targets[previousTarget.current].label} preview kept`,
      );
      return;
    }
    if (targetPreviewReady) {
      setDisplayTarget(state.target);
      setTargetStatus(`${targets[state.target].label} ${targets[state.target].ratio} verified`);
      targetTransitionFrame.current = requestAnimationFrame(() => {
        targetTransitionFrame.current = undefined;
        setTargetTransitioning(false);
      });
    }
  }, [state.compile.status, state.target, targetPreviewReady, targetTransitioning]);

  useEffect(() => {
    if (!targetTransitioning && displayTarget !== state.target) setDisplayTarget(state.target);
  }, [displayTarget, state.target, targetTransitioning]);

  useEffect(
    () => () => {
      if (targetTransitionFrame.current !== undefined) cancelAnimationFrame(targetTransitionFrame.current);
    },
    [],
  );

  useEffect(() => {
    if (!slideActionsOpen) return;
    const closeOnPointerDown = (event: PointerEvent) => {
      if (!(event.target instanceof Node)) return;
      if (slideActionsButton.current?.contains(event.target) || slideActionsMenu.current?.contains(event.target))
        return;
      setSlideActionsOpen(false);
    };
    const closeOnEscape = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setSlideActionsOpen(false);
      slideActionsButton.current?.focus();
    };
    document.addEventListener("pointerdown", closeOnPointerDown);
    document.addEventListener("keydown", closeOnEscape);
    return () => {
      document.removeEventListener("pointerdown", closeOnPointerDown);
      document.removeEventListener("keydown", closeOnEscape);
    };
  }, [slideActionsOpen]);

  useEffect(() => {
    if (!openMenuOpen) return;
    const closeOnPointerDown = (event: PointerEvent) => {
      if (!(event.target instanceof Node)) return;
      if (openMenuTrigger.current?.contains(event.target) || openMenu.current?.contains(event.target)) return;
      setOpenMenuOpen(false);
    };
    const closeOnEscape = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpenMenuOpen(false);
      openMenuTrigger.current?.focus();
    };
    document.addEventListener("pointerdown", closeOnPointerDown);
    document.addEventListener("keydown", closeOnEscape);
    return () => {
      document.removeEventListener("pointerdown", closeOnPointerDown);
      document.removeEventListener("keydown", closeOnEscape);
    };
  }, [openMenuOpen]);

  const applySemanticPatch = useCallback(
    (patch: DeckPatch) => {
      const resultRevision = applyDeckPatch(state.document, patch).document.provenance.revision;
      if (!firstPatchRecorded.current) {
        firstPatchRecorded.current = true;
        emitMetric({
          schemaVersion: 1,
          name: "first-patch",
          productVersion,
          stage: "edit",
          outcome: "success",
          target: state.target,
          patternId: "metric-grid",
        });
      }
      setPendingSourceEdit({ document: state.document, patch, resultRevision });
      applyPatch(patch);
    },
    [applyPatch, emitMetric, state.document, state.target],
  );

  const performUndo = useCallback(() => {
    setPendingSourceEdit(undefined);
    undo();
  }, [undo]);

  const performRedo = useCallback(() => {
    setPendingSourceEdit(undefined);
    redo();
  }, [redo]);

  const changeTarget = useCallback(
    (target: StudioTarget) => {
      if (target === state.target) return;
      if (targetTransitionFrame.current !== undefined) cancelAnimationFrame(targetTransitionFrame.current);
      targetTransitionFrame.current = undefined;
      previousTarget.current = state.target;
      setPlacedOverflow([]);
      setTargetStatus(`Composing ${targets[target].label} ${targets[target].ratio}…`);
      setTargetTransitioning(true);
      setTarget(target);
    },
    [setTarget, state.target],
  );

  useEffect(() => {
    if (pendingSourceEdit && pendingSourceEdit.resultRevision !== state.document.provenance.revision) {
      setPendingSourceEdit(undefined);
    }
  }, [pendingSourceEdit, state.document.provenance.revision]);

  useEffect(() => {
    if (!readyRun) return;
    const key = `${readyRun.runId}:${readyRun.sourceRevision}:${readyRun.target}`;
    if (lastCompileMetric.current === key) return;
    lastCompileMetric.current = key;
    const diagnosticCodeCounts = readyRun.diagnostics.reduce<Record<string, number>>((counts, diagnostic) => {
      counts[diagnostic.code] = (counts[diagnostic.code] ?? 0) + 1;
      return counts;
    }, {});
    emitMetric({
      schemaVersion: 1,
      name: "compile",
      productVersion,
      stage: "compile",
      outcome: readyRun.diagnostics.some((diagnostic) => diagnostic.severity === "error") ? "failure" : "success",
      target: readyRun.target,
      patternId: "metric-grid",
      diagnosticCodeCounts,
    });
  }, [emitMetric, readyRun]);

  const chooseSlide = useCallback(
    (nodeId: string) => {
      select({ nodeId, kind: "slide" });
      setMode("edit");
    },
    [select],
  );

  const downloadArtifact = useCallback(
    async (kind: StudioArtifactKind) => {
      const descriptor = artifact(readyRun, kind);
      const blocking = readyRun?.diagnostics.some((diagnostic) => diagnostic.severity === "error") ?? true;
      if (!activeClient || !descriptor || blocking || downloading !== undefined) return;
      setDownloading(kind);
      try {
        const filename = await downloadStudioArtifact({ client: activeClient, descriptor, baseName: "board-update" });
        if (kind === "pptx")
          emitMetric({
            schemaVersion: 1,
            name: "pptx-export",
            productVersion,
            stage: "export",
            outcome: "success",
            target: state.target,
            patternId: "metric-grid",
          });
        onToast(`${artifactLabels[kind]} downloaded as ${filename}.`);
      } catch (error) {
        if (kind === "pptx")
          emitMetric({
            schemaVersion: 1,
            name: "pptx-export",
            productVersion,
            stage: "export",
            outcome: "failure",
            target: state.target,
            patternId: "metric-grid",
          });
        onToast(error instanceof Error ? error.message : `${artifactLabels[kind]} download failed.`);
      } finally {
        setDownloading(undefined);
      }
    },
    [activeClient, downloading, emitMetric, onToast, readyRun, state.target],
  );

  const importOwnedPptx = useCallback(
    async (file: File | undefined) => {
      if (!file || importing) return;
      if (!file.name.toLowerCase().endsWith(".pptx")) {
        onToast("Choose a .pptx file to inspect.");
        return;
      }
      if (!activeClient) {
        onToast("Start the local compiler to open a PowerPoint made here.");
        return;
      }
      setImporting(true);
      setImportNotice(undefined);
      try {
        const result = await activeClient.importOwnedPptx(file);
        if (!result.ok) {
          setImportNotice({ kind: result.tier === "invalid" ? "error" : "info", message: result.message });
          onToast(result.message);
          return;
        }
        draftController.createDraftFromDocument(result.document, result.target, "Imported PPTX UI PowerPoint");
        emitMetric({
          schemaVersion: 1,
          name: "source-reopen",
          productVersion,
          stage: "reopen",
          outcome: "success",
          target: result.target,
          patternId: "metric-grid",
        });
        setMode("edit");
        const summary = `${result.message} · ${result.slideCount} slide${result.slideCount === 1 ? "" : "s"} · ${result.generator.package} ${result.generator.version} · ${result.revision}`;
        setImportNotice({ kind: "success", message: summary });
        onToast(result.message);
      } catch (error) {
        const message = error instanceof Error ? error.message : "The local compiler could not inspect this PPTX.";
        setImportNotice({ kind: "error", message });
        onToast(message);
      } finally {
        setImporting(false);
        if (importInput.current) importInput.current.value = "";
      }
    },
    [activeClient, draftController.createDraftFromDocument, emitMetric, importing, onToast],
  );

  const inspectTemplate = useCallback(
    async (file: File | undefined) => {
      if (!file || inspectingTemplate) return;
      if (!file.name.toLowerCase().endsWith(".pptx")) {
        onToast("Choose a .pptx file to use as a template.");
        return;
      }
      if (!activeClient) {
        onToast("Start the local compiler to inspect a PowerPoint template.");
        return;
      }
      setInspectingTemplate(true);
      setImportNotice(undefined);
      try {
        const result = await activeClient.inspectTemplate(file);
        if (!result.ok) {
          setImportNotice({ kind: "error", message: result.message });
          onToast(result.message);
          return;
        }
        setPendingTemplate({ inspection: result, fileName: file.name });
        setImportNotice({
          kind: "info",
          message: `${result.message} · ${result.spec.layouts.length} layouts · original retained unchanged until this local session expires`,
        });
        onToast(result.message);
      } catch (error) {
        const message =
          error instanceof Error ? error.message : "The local compiler could not inspect this PowerPoint template.";
        setImportNotice({ kind: "error", message });
        onToast(message);
      } finally {
        setInspectingTemplate(false);
        if (templateInput.current) templateInput.current.value = "";
      }
    },
    [activeClient, inspectingTemplate, onToast],
  );

  const inspectDeckSpec = useCallback(
    async (file: File | undefined) => {
      if (!file || inspectingDeckSpec) return;
      setInspectingDeckSpec(true);
      setImportNotice(undefined);
      try {
        const summary = await inspectDeckSpecFile(file, state.target);
        let diagnosticCount: number | undefined;
        if (activeClient) {
          const response = await activeClient.compile(summary.document, summary.target, {
            documentKey: `import_${Date.now().toString(36)}`,
          });
          diagnosticCount = response.diagnostics?.length ?? 0;
        }
        setPendingDeckSpec({ summary, ...(diagnosticCount === undefined ? {} : { diagnosticCount }) });
      } catch (error) {
        const message = error instanceof Error ? error.message : "Presentation source could not be inspected.";
        setImportNotice({ kind: "error", message });
        onToast(message);
      } finally {
        setInspectingDeckSpec(false);
        if (deckSpecInput.current) deckSpecInput.current.value = "";
      }
    },
    [activeClient, inspectingDeckSpec, onToast, state.target],
  );

  const confirmDeckSpecImport = useCallback(() => {
    if (!pendingDeckSpec) return;
    draftController.createDraftFromDocument(
      pendingDeckSpec.summary.document,
      pendingDeckSpec.summary.target,
      importDraftName(pendingDeckSpec.summary.fileName),
    );
    setImportNotice({
      kind: "success",
      message: `Presentation source opened · revision ${pendingDeckSpec.summary.revision}`,
    });
    emitMetric({
      schemaVersion: 1,
      name: "source-reopen",
      productVersion,
      stage: "reopen",
      outcome: "success",
      target: pendingDeckSpec.summary.target,
      patternId: "metric-grid",
    });
    setPendingDeckSpec(undefined);
    setMode("edit");
    onToast("Presentation source imported as a new local draft.");
  }, [draftController.createDraftFromDocument, emitMetric, onToast, pendingDeckSpec]);

  const closeTemplateBridge = useCallback(() => setPendingTemplate(undefined), []);

  const deleteAllDrafts = useCallback(() => {
    if (
      !window.confirm(
        "Delete every local draft from this browser? Export a source JSON file first if you need a recovery copy.",
      )
    )
      return;
    void draftController
      .deleteAll()
      .then(() => onToast("All local drafts were deleted from this browser."))
      .catch((error: unknown) =>
        onToast(error instanceof Error ? error.message : "Local drafts could not be deleted."),
      );
  }, [draftController.deleteAll, onToast]);

  const addSlide = useCallback(
    (duplicate = false) => {
      if (!selectedSlide) return;
      const placement = parentIndex(state.document).get(selectedSlide.id);
      if (!placement) return;
      const newId = `${selectedSlide.id}-${duplicate ? "copy" : "new"}-${Date.now().toString(36)}`;
      const text = duplicate
        ? undefined
        : {
            [`${selectedSlide.id}--header--eyebrow`]: "NEW",
            [`${selectedSlide.id}--header--title`]: "Make the next point unmistakable.",
            [`${selectedSlide.id}--header--description`]:
              "Start from semantic content, then compile the target that needs to receive it.",
          };
      const node = serializeDeckSpecSubtree(state.document, selectedSlide.id, {
        rootId: newId,
        ...(text === undefined ? {} : { text }),
      });
      applyPatch(
        createInsertChildPatch(
          state.document,
          placement.parentId,
          node,
          placement.index + 1,
          duplicate ? `Duplicate slide ${selectedSlide.id}` : `Add slide after ${selectedSlide.id}`,
        ),
      );
      select({ nodeId: newId, kind: "slide" });
      onToast(duplicate ? "Semantic slide duplicated with a new ID namespace." : "New semantic slide added.");
    },
    [applyPatch, onToast, select, selectedSlide, state.document],
  );

  const removeSlide = useCallback(() => {
    if (!selectedSlide || deckSlides.length <= 1) return;
    if (
      !window.confirm(
        `Delete “${deckSlides.find((slide) => slide.node.id === selectedSlide.id)?.title ?? "this slide"}”? You can undo this change.`,
      )
    )
      return;
    applyPatch(createRemoveNodePatch(state.document, selectedSlide.id, `Remove slide ${selectedSlide.id}`));
    onToast("Slide removed. Undo is available.");
  }, [applyPatch, deckSlides, onToast, selectedSlide, state.document]);

  useEffect(() => {
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      const target = event.target;
      if (
        target instanceof Element &&
        (target.closest(
          "input, textarea, select, [contenteditable]:not([contenteditable='false']), [role='textbox']",
        ) ||
          (target instanceof HTMLElement &&
            (target.isContentEditable ||
              target.contentEditable === "true" ||
              target.contentEditable === "plaintext-only")) ||
          target.closest("dialog[open], [role='dialog'][aria-modal='true']"))
      )
        return;
      if (document.querySelector("dialog[open], [role='dialog'][aria-modal='true']")) return;
      if (!(event.metaKey || event.ctrlKey) || event.key.toLowerCase() !== "z") return;
      event.preventDefault();
      if (event.shiftKey) performRedo();
      else performUndo();
    };
    document.addEventListener("keydown", onKeyDown);
    return () => document.removeEventListener("keydown", onKeyDown);
  }, [performRedo, performUndo]);

  const selectFromCanvas = useCallback(
    (nodeId: string) => {
      if (!nodeById(state.document, nodeId)) return;
      select({ nodeId, kind: "node" });
    },
    [select, state.document],
  );

  const reorderFromCanvas = useCallback(
    (sourceNodeId: string, targetNodeId: string) => {
      if (!canvasEnabled || !selectedSlide) return;
      const source = metricCardForNode(state.document, selectedSlide.id, sourceNodeId);
      const target = metricCardForNode(state.document, selectedSlide.id, targetNodeId);
      if (!source || !target || source.id === target.id) return;
      const sourcePlacement = parentIndex(state.document).get(source.id);
      const targetPlacement = parentIndex(state.document).get(target.id);
      if (!sourcePlacement || !targetPlacement || sourcePlacement.parentId !== targetPlacement.parentId) return;
      applySemanticPatch(createReorderPatch(state.document, source.id, target.id, `Reorder ${source.id} on canvas`));
      select({ nodeId: source.id, kind: "node" });
      onToast("Metric reordered in auto layout.");
    },
    [applySemanticPatch, canvasEnabled, onToast, select, selectedSlide, state.document],
  );

  const editTextFromCanvas = useCallback(
    (nodeId: string, text: string) => {
      if (!nodeById(state.document, nodeId)) return;
      applySemanticPatch(
        createSetTextPatch(state.document, nodeId, text, `Edit ${editableLabel(nodeId).toLowerCase()}`),
      );
    },
    [applySemanticPatch, state.document],
  );

  const resizeSectionGap = useCallback(
    (nextGap: number) => {
      if (!selectedSlide) return;
      const currentStyle =
        typeof selectedSlide.props.style === "object" && selectedSlide.props.style !== null
          ? (selectedSlide.props.style as Readonly<Record<string, unknown>>)
          : {};
      const gap = clampSectionGap(nextGap);
      applySemanticPatch(
        createSetPropsPatch(
          state.document,
          selectedSlide.id,
          { style: { ...currentStyle, gap } },
          [],
          `Set section gap to ${gap}`,
        ),
      );
      onToast(`Section spacing set to ${gap}.`);
    },
    [applySemanticPatch, onToast, selectedSlide, state.document],
  );

  const editStyleFromCanvas = useCallback(
    (nodeId: string, style: Readonly<Record<string, unknown>>) => {
      if (!canvasEnabled) return;
      const node = nodeById(state.document, nodeId);
      if (!node) return;
      const currentStyle =
        typeof node.props.style === "object" && node.props.style !== null
          ? (node.props.style as Readonly<Record<string, unknown>>)
          : {};
      if (style.position === "absolute" && currentStyle.position !== "absolute") {
        draftController.placementMemory.snapshotOnFirstPlace(nodeId, currentStyle);
        draftController.flushPlacementMemory();
      }
      const label = editableLabel(nodeId).toLowerCase();
      const moved =
        style.position === "absolute" &&
        typeof style.left === "number" &&
        typeof style.top === "number" &&
        (style.left !== currentStyle.left || style.top !== currentStyle.top);
      const resized =
        typeof style.width === "number" &&
        typeof style.height === "number" &&
        (style.width !== currentStyle.width || style.height !== currentStyle.height);
      const reason =
        moved && !resized
          ? `Move ${label}`
          : resized && !moved
            ? `Resize ${label}`
            : moved || resized
              ? `Place ${label}`
              : `Set ${label} spacing`;
      applySemanticPatch(
        createSetPropsPatch(state.document, nodeId, { style: { ...currentStyle, ...style } }, [], reason),
      );
    },
    [applySemanticPatch, canvasEnabled, draftController, state.document],
  );

  const readCanvasStyle = useCallback(
    (nodeId: string): OverlayNodeStyle | undefined => {
      const node = nodeById(state.document, nodeId);
      const style =
        typeof node?.props.style === "object" && node.props.style !== null
          ? (node.props.style as Readonly<Record<string, unknown>>)
          : undefined;
      if (!style) return undefined;
      return {
        ...(typeof style.gap === "number" ? { gap: style.gap } : {}),
        ...(typeof style.columnGap === "number" ? { columnGap: style.columnGap } : {}),
        ...(typeof style.rowGap === "number" ? { rowGap: style.rowGap } : {}),
        ...("padding" in style ? { padding: style.padding } : {}),
        ...(typeof style.position === "string" ? { position: style.position } : {}),
        ...(typeof style.left === "number" ? { left: style.left } : {}),
        ...(typeof style.top === "number" ? { top: style.top } : {}),
        ...(typeof style.width === "number" ? { width: style.width } : {}),
        ...(typeof style.height === "number" ? { height: style.height } : {}),
      };
    },
    [state.document],
  );

  const persistCanvasMeasure = useCallback(
    (nodeId: string, kind: MeasureKind) => {
      if (!canvasEnabled) return false;
      const node = nodeById(state.document, nodeId);
      if (!node) return false;
      const slide = enclosingSlide(state.document, nodeId);
      const slideHasMetricGrid =
        slide !== undefined &&
        Object.values(state.document.structure.nodes).some((candidate) => {
          if (enclosingSlide(state.document, candidate.id)?.id !== slide.id) return false;
          const role = candidate.props.role;
          return typeof role === "string" && role.startsWith("pptx-ui.pattern/metric-grid");
        });
      const patternRole = typeof node.props.role === "string" ? node.props.role : undefined;
      return survivesCompose(kind === "gap" ? "set-gap" : "set-padding", {
        nodeId,
        nodeType: node.type,
        ...(patternRole === undefined ? {} : { patternRole }),
        slideHasMetricGrid,
      });
    },
    [canvasEnabled, state.document],
  );

  const persistCanvasFreeform = useCallback(
    (nodeId: string) => {
      if (!canvasEnabled) return false;
      const node = nodeById(state.document, nodeId);
      if (!node) return false;
      const patternRole = typeof node.props.role === "string" ? node.props.role : undefined;
      const position = nodeStylePosition(node);
      return survivesCompose("place", {
        nodeId,
        nodeType: node.type,
        ...(patternRole === undefined ? {} : { patternRole }),
        ...(position === undefined ? {} : { position }),
      });
    },
    [canvasEnabled, state.document],
  );

  const composedParents = useMemo(
    () => persistParentIndex(state.document, state.target),
    [state.document, state.target],
  );
  const readCanvasParentId = useCallback((nodeId: string) => composedParents.get(nodeId)?.parentId, [composedParents]);
  const layoutArtifact = artifact(state.currentRun, "layout");

  useEffect(() => {
    if (!activeClient || !layoutArtifact) {
      setLayoutSnapshot(undefined);
      return;
    }
    setLayoutSnapshot(undefined);
    const controller = new AbortController();
    void activeClient
      .artifact(layoutArtifact, { signal: controller.signal })
      .then(readBlobText)
      .then((text) => {
        if (controller.signal.aborted) return;
        const parsed = JSON.parse(text) as LayoutSnapshot;
        setLayoutSnapshot(parsed);
      })
      .catch(() => {
        if (!controller.signal.aborted) setLayoutSnapshot(undefined);
      });
    return () => controller.abort();
  }, [activeClient, layoutArtifact]);

  useEffect(() => {
    if (overflowSession.current.target !== state.target) {
      overflowSession.current = { target: state.target, readySeen: false, dismissed: new Set() };
      setPlacedOverflow([]);
    }
  }, [state.target]);

  useEffect(() => {
    if (targetPreviewReady) overflowSession.current.readySeen = true;
    if (!overflowSession.current.readySeen) return;
    if (state.compile.status !== "ready" || state.compile.run.target !== state.target) return;
    const overflowing = layoutSnapshot
      ? overflowingPlacedIdsFromLayout(state.document, layoutSnapshot, state.target)
      : overlayScan
        ? overflowingPlacedIdsFromOverlay(state.document, overlayScan.rects, overlayScan.slide)
        : undefined;
    if (overflowing === undefined) return;
    setPlacedOverflow(overflowing.filter((id) => !overflowSession.current.dismissed.has(id)));
  }, [layoutSnapshot, overlayScan, state.compile, state.document, state.target, targetPreviewReady]);

  const remappedTarget = useRef<string | undefined>(undefined);
  useEffect(() => {
    if (!targetPreviewReady || !preview.html) return;
    const key = `${state.target}:${preview.loadedDescriptor?.url ?? preview.html.length}`;
    if (remappedTarget.current === key) return;
    remappedTarget.current = key;
    const selectedId = state.selection?.nodeId;
    if (!selectedId) return;
    if (preview.html.includes(`data-node-id="${selectedId}"`)) return;
    if (isDurableMetricGridLayoutId(selectedId)) {
      const slideId = selectedId.replace(/--metrics--layout-wide$/u, "");
      const firstFlow = metricCards(state.document, slideId).find((card) => !isPlacedNode(card));
      select(firstFlow ? { nodeId: firstFlow.id, kind: "node" } : undefined);
      return;
    }
    select(undefined);
  }, [
    preview.html,
    preview.loadedDescriptor?.url,
    select,
    state.document,
    state.selection?.nodeId,
    state.target,
    targetPreviewReady,
  ]);

  const returnNodeToFlow = useCallback(
    (nodeId: string) => {
      const prior = draftController.placementMemory.priorStyle(nodeId);
      const node = nodeById(state.document, nodeId);
      const position = nodeStylePosition(node);
      if (
        !prior ||
        !node ||
        !survivesCompose("return-to-flow", {
          nodeId,
          nodeType: node.type,
          ...(position === undefined ? {} : { position }),
        })
      )
        return;
      applySemanticPatch(createReturnToFlowPatch(state.document, nodeId, prior));
      draftController.placementMemory.clear(nodeId);
      draftController.flushPlacementMemory();
      overflowSession.current.dismissed.add(nodeId);
      setPlacedOverflow((ids) => ids.filter((id) => id !== nodeId));
      onToast(`Returned ${editableLabel(nodeId).toLowerCase()} to flow.`);
    },
    [applySemanticPatch, draftController, onToast, state.document],
  );

  const dismissPlacedOverflow = useCallback(() => {
    for (const id of placedOverflow) overflowSession.current.dismissed.add(id);
    setPlacedOverflow([]);
  }, [placedOverflow]);

  const dismissFlowHint = useCallback(() => {
    dismissFlowBanner();
    setFlowBannerOpen(false);
  }, []);

  if (!selectedSlide) return null;
  const selectedSlideStyle =
    typeof selectedSlide.props.style === "object" && selectedSlide.props.style !== null
      ? (selectedSlide.props.style as Readonly<Record<string, unknown>>)
      : {};
  const sectionGap = typeof selectedSlideStyle.gap === "number" ? selectedSlideStyle.gap : 22;
  const selectedSlideRecord = deckSlides.find((slide) => slide.node.id === selectedSlide.id);
  const canExport =
    Boolean(activeClient && artifact(readyRun, "pptx")) &&
    !(readyRun?.diagnostics.some((diagnostic) => diagnostic.severity === "error") ?? true);
  const exportDisabledReason = readyRun?.diagnostics.some((diagnostic) => diagnostic.severity === "error")
    ? "Resolve blocking compiler errors before downloading this revision."
    : undefined;
  const previewUpdating =
    preview.html !== undefined &&
    (preview.refreshing ||
      state.compile.status === "stale" ||
      state.compile.status === "queued" ||
      state.compile.status === "running");
  const compileStatusDetail =
    state.compile.status === "ready" ? `Verified ${state.compile.run.compiledRevision}` : compileLabel(state.compile);
  const selectedPersistParentId = state.selection?.nodeId ? readCanvasParentId(state.selection.nodeId) : undefined;
  const selectedPlacementStyle = state.selection?.nodeId
    ? draftController.placementMemory.priorStyle(state.selection.nodeId)
    : undefined;

  return (
    <div
      className="studio"
      id="studio-canvas"
      data-target={state.target}
      data-canvas-target={displayTarget}
      data-mode={mode}
    >
      <header className="studio-workspace-header">
        <div className="studio-documentbar">
          <div className="studio-identity">
            <span className="studio-mark" aria-hidden="true">
              <span />
            </span>
            <span className="studio-document-name">
              <strong>Board update</strong>
              <small>Presentation</small>
            </span>
            <span
              className={`studio-save visually-hidden status-${state.compile.status}`}
              aria-label={compileStatusDetail}
              title={compileStatusDetail}
              aria-live="polite"
            >
              {compileLabel(state.compile)}
            </span>
          </div>
          <div className="studio-document-actions">
            <div className="studio-open-group relative flex" role="group" aria-label="Open presentation">
              <button
                className="button button-quiet button-editor rounded-r-none border-r-0 !px-2.5"
                type="button"
                aria-label="Open PowerPoint"
                disabled={importing}
                onClick={() => importInput.current?.click()}
              >
                <FileUp aria-hidden="true" />
                <span>{importing ? "Opening…" : "Open"}</span>
              </button>
              <button
                ref={openMenuTrigger}
                className="button button-quiet button-editor !size-9 rounded-l-none px-0 max-sm:!size-11"
                type="button"
                aria-label="More ways to open"
                aria-haspopup="menu"
                aria-expanded={openMenuOpen}
                aria-controls="open-presentation-menu"
                onClick={() => {
                  setOpenMenuOpen((open) => !open);
                  setSlideActionsOpen(false);
                }}
              >
                <ChevronDown aria-hidden="true" />
              </button>
              {openMenuOpen ? (
                <div
                  ref={openMenu}
                  className="absolute top-[48px] right-0 z-30 w-56 origin-top-right overflow-hidden rounded-xl bg-popover p-1.5 text-popover-foreground shadow-2xl ring-1 ring-black/5 animate-in fade-in-0 zoom-in-95 slide-in-from-top-1 duration-150"
                  id="open-presentation-menu"
                  role="menu"
                  aria-label="Open presentation"
                >
                  <button
                    className={menuItemClass}
                    type="button"
                    role="menuitem"
                    disabled={inspectingDeckSpec}
                    onClick={() => {
                      setOpenMenuOpen(false);
                      deckSpecInput.current?.click();
                    }}
                  >
                    <FileJson2 aria-hidden="true" />
                    <span>
                      <strong>{inspectingDeckSpec ? "Checking…" : "Open source file"}</strong>
                      <small>Structured JSON from PPTX UI</small>
                    </span>
                  </button>
                  <button
                    className={menuItemClass}
                    type="button"
                    role="menuitem"
                    disabled={inspectingTemplate}
                    onClick={() => {
                      setOpenMenuOpen(false);
                      templateInput.current?.click();
                    }}
                  >
                    <FileStack aria-hidden="true" />
                    <span>
                      <strong>{inspectingTemplate ? "Inspecting…" : "Use a template"}</strong>
                      <small>Fill a branded PowerPoint</small>
                    </span>
                  </button>
                </div>
              ) : null}
            </div>
            <DraftMenu
              {...(draftController.activeDraftId === undefined ? {} : { activeDraftId: draftController.activeDraftId })}
              drafts={draftController.drafts}
              saveState={draftController.saveState}
              onDeleteAll={deleteAllDrafts}
              onRestore={(id) => void draftController.restoreDraft(id)}
            />
            <button
              className={`icon-button ${mode === "proof" ? "is-active" : ""}`}
              type="button"
              aria-label="View compiler proof"
              title="Compiler details"
              aria-pressed={mode === "proof"}
              onClick={() => setMode("proof")}
            >
              <ShieldCheck aria-hidden="true" />
            </button>
            <div className="studio-export-action">
              <ArtifactMenu
                {...(state.currentRun === undefined ? {} : { currentRun: state.currentRun })}
                {...(canExport && readyRun ? { readyRun } : {})}
                {...(exportDisabledReason === undefined ? {} : { disabledReason: exportDisabledReason })}
                {...(downloading === undefined ? {} : { downloading })}
                onDownload={(kind) => void downloadArtifact(kind)}
              />
            </div>
          </div>
        </div>
      </header>
      <input
        ref={importInput}
        type="file"
        hidden
        accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
        onChange={(event) => void importOwnedPptx(event.currentTarget.files?.[0])}
      />
      <input
        ref={templateInput}
        type="file"
        hidden
        accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
        onChange={(event) => void inspectTemplate(event.currentTarget.files?.[0])}
      />
      <input
        ref={deckSpecInput}
        type="file"
        hidden
        accept=".json,.pptx-ui.json,application/json"
        onChange={(event) => void inspectDeckSpec(event.currentTarget.files?.[0])}
      />
      {draftController.conflict ? (
        <DraftConflictBanner
          conflict={draftController.conflict}
          onOpenAsCopy={() => void draftController.openConflictAsCopy()}
          onReload={() => void draftController.reloadConflict()}
        />
      ) : null}
      {importNotice ? (
        <p className={`studio-import-status status-${importNotice.kind}`} role="status" aria-live="polite">
          <span aria-hidden="true">
            {importNotice.kind === "success" ? "✓" : importNotice.kind === "error" ? "!" : "i"}
          </span>
          {importNotice.message}
        </p>
      ) : null}
      {flowBannerOpen ? (
        <p className="studio-import-status status-info" role="status">
          <span aria-hidden="true">i</span>Cards stay in Metric Grid. Drag to reorder. Spacing handles change gaps.
          <button className="button button-quiet button-editor" type="button" onClick={dismissFlowHint}>
            Got it
          </button>
        </p>
      ) : null}
      {placedOverflow.length > 0 ? (
        <p className="studio-import-status status-info" role="status" data-placed-overflow="true">
          <span aria-hidden="true">!</span>
          <strong>{targets[state.target].label} recomposed.</strong>{" "}
          {editableLabel(placedOverflow[0] ?? "").toLowerCase()} is still placed and sits outside this{" "}
          {presentationTargets[state.target].width}×{presentationTargets[state.target].height} slide.
          {draftController.placementMemory.priorStyle(placedOverflow[0] ?? "") ? (
            <button
              className="button button-quiet button-editor"
              type="button"
              onClick={() => returnNodeToFlow(placedOverflow[0]!)}
            >
              Return to flow
            </button>
          ) : null}
          <button className="button button-quiet button-editor" type="button" onClick={dismissPlacedOverflow}>
            Keep placed
          </button>
        </p>
      ) : null}
      {targetStatus ? (
        <p className="visually-hidden" role="status" aria-live="polite">
          {targetStatus}
        </p>
      ) : null}
      <div className="studio-layout">
        <aside className="slide-rail" aria-label="Deck slides">
          <div className="rail-header relative flex min-h-8 items-center justify-between gap-1">
            <div className="rail-label">
              Slides <span>{String(deckSlides.length).padStart(2, "0")}</span>
            </div>
            <div className="slide-actions relative shrink-0">
              <button
                ref={slideActionsButton}
                className="slide-actions-trigger relative grid size-11 place-items-center border-0 bg-transparent p-0 text-muted-foreground transition-colors duration-150 before:absolute before:inset-1.5 before:rounded-lg before:bg-transparent before:transition-colors hover:text-foreground hover:before:bg-black/5 aria-expanded:text-foreground aria-expanded:before:bg-black/5 [&>svg]:relative [&>svg]:z-[1] [&>svg]:size-[17px]"
                type="button"
                aria-label="Slide actions"
                aria-haspopup="menu"
                aria-expanded={slideActionsOpen}
                aria-controls="slide-actions-menu"
                onClick={() => setSlideActionsOpen((open) => !open)}
              >
                <MoreHorizontal aria-hidden="true" />
              </button>
              {slideActionsOpen ? (
                <div
                  ref={slideActionsMenu}
                  className="slide-actions-menu absolute top-[46px] left-0 z-20 w-44 origin-top-left overflow-hidden rounded-xl bg-white/98 p-1.5 shadow-2xl ring-1 ring-black/5 animate-in fade-in-0 zoom-in-95 slide-in-from-top-1 duration-150"
                  id="slide-actions-menu"
                  role="menu"
                  aria-label="Slide actions"
                >
                  <button
                    className={menuItemClass}
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setSlideActionsOpen(false);
                      addSlide(true);
                    }}
                  >
                    <Copy aria-hidden="true" />
                    <span>
                      <strong>Duplicate</strong>
                      <small>Create a copy of this slide</small>
                    </span>
                  </button>
                  <button
                    className={cn(menuItemClass, "text-destructive [&_strong]:text-destructive")}
                    type="button"
                    role="menuitem"
                    onClick={() => {
                      setSlideActionsOpen(false);
                      removeSlide();
                    }}
                    disabled={deckSlides.length <= 1}
                  >
                    <Trash2 aria-hidden="true" />
                    <span>
                      <strong>Delete</strong>
                      <small>Undo remains available</small>
                    </span>
                  </button>
                </div>
              ) : null}
            </div>
          </div>
          <div className="slide-list" role="group" aria-label="Choose a slide">
            {deckSlides.map((item) => (
              <button
                key={item.node.id}
                type="button"
                className={`slide-thumb ${item.node.id === selectedSlide.id ? "is-current" : ""}`}
                onClick={() => chooseSlide(item.node.id)}
                aria-pressed={item.node.id === selectedSlide.id}
              >
                <span className="slide-thumb-inner">
                  <span className="slide-thumb-index">Slide {item.index + 1}</span>{" "}
                  <span className="slide-thumb-title">{item.title}</span>
                  <span className="slide-thumb-lines" aria-hidden="true">
                    <i />
                    <i />
                    <i />
                  </span>
                  <span className="slide-thumb-metrics" aria-hidden="true">
                    {metricCards(state.document, item.node.id)
                      .slice(0, 4)
                      .map((metric) => (
                        <b key={metric.id} />
                      ))}
                  </span>
                </span>
              </button>
            ))}
          </div>
          <button className="add-slide" type="button" onClick={() => addSlide(false)}>
            <Plus aria-hidden="true" /> Add slide
          </button>
        </aside>
        <section className="canvas-column" aria-label="Presentation editor">
          <div className="canvas-toolbar">
            <div className="canvas-tools">
              <div className="canvas-history" role="group" aria-label="History">
                <button
                  type="button"
                  onClick={performUndo}
                  aria-label="Undo last semantic change"
                  title="Undo (Cmd/Ctrl+Z)"
                  disabled={state.undo.length === 0}
                >
                  <Undo2 aria-hidden="true" />
                </button>
                <button
                  type="button"
                  onClick={performRedo}
                  aria-label="Redo last semantic change"
                  title="Redo (Cmd/Ctrl+Shift+Z)"
                  disabled={state.redo.length === 0}
                >
                  <Redo2 aria-hidden="true" />
                </button>
              </div>
              <Tabs
                className="w-auto gap-0"
                value={mode}
                onValueChange={(value) => {
                  if (value === "edit" || value === "code") setMode(value);
                }}
              >
                <TabsList aria-label="Editor mode" className="h-8 rounded-lg bg-muted/70 p-0.5 max-sm:h-[48px]">
                  {(["edit", "code"] as const).map((option) => (
                    <TabsTrigger
                      key={option}
                      value={option}
                      className="min-w-12 px-2.5 text-[10px] font-semibold max-sm:min-h-11 max-sm:min-w-14"
                    >
                      {option.charAt(0).toUpperCase()}
                      {option.slice(1)}
                    </TabsTrigger>
                  ))}
                </TabsList>
              </Tabs>
            </div>
            <Select
              value={state.target}
              onValueChange={(value) => {
                if (value === "wide" || value === "standard" || value === "portrait") changeTarget(value);
              }}
            >
              <SelectTrigger
                aria-label="Slide size"
                className="!h-8 w-[82px] rounded-lg bg-background px-2 text-[10px] font-semibold shadow-none max-sm:!h-11 max-sm:w-full"
              >
                <span className="ratio-glyph" data-ratio={state.target} aria-hidden="true" />
                <SelectValue>{targets[state.target].ratio}</SelectValue>
              </SelectTrigger>
              <SelectContent align="end">
                {(Object.keys(targets) as StudioTarget[]).map((target) => (
                  <SelectItem key={target} value={target} className="min-h-9 text-xs">
                    <span className="ratio-glyph" data-ratio={target} aria-hidden="true" />
                    {targets[target].label}{" "}
                    <span className="font-mono text-[10px] text-muted-foreground">{targets[target].ratio}</span>
                  </SelectItem>
                ))}
              </SelectContent>
            </Select>
          </div>
          <div className="canvas-stage">
            <article
              className={cn(
                "slide-canvas",
                mode === "edit" && targetTransitioning && "is-target-transitioning",
                mode === "edit" && targetPreviewReady && "is-target-ready",
              )}
              aria-label={`${selectedSlideRecord?.title ?? "Current slide"} compiler preview`}
            >
              {mode === "code" ? (
                <Suspense fallback={<PanelLoading label="Loading canonical source…" />}>
                  <CodePanel document={state.document} />
                </Suspense>
              ) : mode === "proof" ? (
                <Suspense fallback={<PanelLoading label="Loading proof bundle…" />}>
                  <ProofPanel
                    compile={state.compile}
                    {...(state.currentRun === undefined ? {} : { run: state.currentRun })}
                    canExport={canExport}
                    exporting={downloading === "pptx"}
                    onExport={() => void downloadArtifact("pptx")}
                    onSelectDiagnostic={(nodeId) => {
                      if (nodeById(state.document, nodeId)) select({ nodeId, kind: "node" });
                      setMode("edit");
                    }}
                  />
                </Suspense>
              ) : (
                <PreviewFrame
                  compile={state.compile}
                  {...(preview.error === undefined ? {} : { error: preview.error })}
                  {...(preview.html === undefined ? {} : { previewHtml: preview.html })}
                  {...(state.selection?.nodeId === undefined ? {} : { selectedNodeId: state.selection.nodeId })}
                  slideId={selectedSlide.id}
                  sectionGap={sectionGap}
                  title={selectedSlideRecord?.title ?? "Compiled slide preview"}
                  semanticCanvas={canvasEnabled}
                  onSelectNode={selectFromCanvas}
                  onReorderNode={reorderFromCanvas}
                  onSectionGapChange={resizeSectionGap}
                  onSetStyle={editStyleFromCanvas}
                  onSetText={editTextFromCanvas}
                  persistMeasure={persistCanvasMeasure}
                  persistFreeform={persistCanvasFreeform}
                  readParentId={readCanvasParentId}
                  readStyle={readCanvasStyle}
                  onOverlayRects={(rects, slide) => setOverlayScan({ rects, slide })}
                />
              )}
              {mode === "edit" && previewUpdating ? (
                <span className="preview-update-status" role="status">
                  <span className="visually-hidden">Updating preview…</span>
                </span>
              ) : null}
            </article>
          </div>
        </section>
        <SemanticInspector
          document={state.document}
          slide={selectedSlide}
          selection={state.selection}
          {...(selectedPersistParentId === undefined ? {} : { persistParentId: selectedPersistParentId })}
          {...(selectedPlacementStyle === undefined ? {} : { placementPriorStyle: selectedPlacementStyle })}
          onReturnToFlow={returnNodeToFlow}
          onSelect={select}
          onPatch={applySemanticPatch}
          onToast={onToast}
          sourceWriteback={
            <SourceWritebackPanel
              {...(activeClient === undefined ? {} : { client: activeClient })}
              compileVerified={readyRun !== undefined}
              document={state.document}
              onApplied={() => setPendingSourceEdit(undefined)}
              onToast={onToast}
              {...(pendingSourceEdit === undefined ? {} : { pending: pendingSourceEdit })}
              {...(state.selection?.nodeId === undefined ? {} : { selectionNodeId: state.selection.nodeId })}
              {...(sourceMap === undefined ? {} : { sourceMap })}
            />
          }
        />
      </div>
      {pendingDeckSpec ? (
        <ImportDeckSpecDialog
          summary={pendingDeckSpec.summary}
          returnFocusRef={openMenuTrigger}
          {...(pendingDeckSpec.diagnosticCount === undefined
            ? {}
            : { diagnosticCount: pendingDeckSpec.diagnosticCount })}
          onCancel={() => setPendingDeckSpec(undefined)}
          onConfirm={confirmDeckSpecImport}
        />
      ) : null}
      {pendingTemplate && activeClient ? (
        <TemplateBridgeDialog
          client={activeClient}
          document={state.document}
          fileName={pendingTemplate.fileName}
          inspection={pendingTemplate.inspection}
          returnFocusRef={openMenuTrigger}
          onClose={closeTemplateBridge}
          onToast={onToast}
        />
      ) : null}
    </div>
  );
}

function PanelLoading({ label }: { readonly label: string }) {
  return (
    <div className="studio-empty" role="status">
      <span className="studio-spinner" aria-hidden="true" />
      <strong>{label}</strong>
    </div>
  );
}

function PreviewFrame({
  compile,
  error,
  onOverlayRects,
  onReorderNode,
  onSectionGapChange,
  onSelectNode,
  onSetStyle,
  onSetText,
  persistFreeform,
  persistMeasure,
  previewHtml,
  readParentId,
  readStyle,
  sectionGap,
  selectedNodeId,
  semanticCanvas,
  slideId,
  title,
}: {
  readonly compile: StudioCompileState;
  readonly error?: string;
  readonly onOverlayRects?: (rects: readonly OverlayRect[], slide: Pick<OverlayRect, "width" | "height">) => void;
  readonly onReorderNode: (sourceNodeId: string, targetNodeId: string) => void;
  readonly onSectionGapChange: (gap: number) => void;
  readonly onSelectNode: (nodeId: string) => void;
  readonly onSetStyle: (nodeId: string, style: Readonly<Record<string, unknown>>) => void;
  readonly onSetText: (nodeId: string, text: string) => void;
  readonly persistFreeform: (nodeId: string) => boolean;
  readonly persistMeasure: (nodeId: string, kind: MeasureKind) => boolean;
  readonly previewHtml?: string;
  readonly readParentId: (nodeId: string) => string | undefined;
  readonly readStyle: (nodeId: string) => OverlayNodeStyle | undefined;
  readonly sectionGap: number;
  readonly selectedNodeId?: string;
  readonly semanticCanvas: boolean;
  readonly slideId: string;
  readonly title: string;
}) {
  const frame = useRef<HTMLIFrameElement>(null);
  const overlayRef = useRef<ReturnType<typeof installStudioPreviewOverlay> | undefined>(undefined);
  const [committedSrcDoc, setCommittedSrcDoc] = useState(previewHtml);
  const pendingSrcDoc = useRef(previewHtml);
  const selectedNodeIdRef = useRef(selectedNodeId);
  selectedNodeIdRef.current = selectedNodeId;
  const callbacks = useRef({
    onOverlayRects,
    onReorderNode,
    onSectionGapChange,
    onSelectNode,
    onSetStyle,
    onSetText,
    persistFreeform,
    persistMeasure,
    readParentId,
    readStyle,
  });
  callbacks.current = {
    onOverlayRects,
    onReorderNode,
    onSectionGapChange,
    onSelectNode,
    onSetStyle,
    onSetText,
    persistFreeform,
    persistMeasure,
    readParentId,
    readStyle,
  };
  useEffect(() => {
    pendingSrcDoc.current = previewHtml;
    if (previewHtml === undefined) return;
    const overlay = overlayRef.current;
    if (!overlay?.hasActiveTextEdit()) {
      setCommittedSrcDoc(previewHtml);
      return;
    }
    const timer = window.setTimeout(() => {
      overlay.cancelTextEdit();
      setCommittedSrcDoc(pendingSrcDoc.current);
    }, SRC_DOC_HOLD_MS);
    return () => window.clearTimeout(timer);
  }, [previewHtml]);
  useEffect(() => {
    const iframe = frame.current;
    if (!iframe || !committedSrcDoc) return;
    let activeDocument: Document | undefined;
    const connect = () => {
      const iframeDocument = iframe.contentDocument;
      if (!iframeDocument) return;
      if (iframeDocument === activeDocument && overlayRef.current?.style.isConnected) {
        overlayRef.current.sync({
          slideId,
          sectionGap,
          ...(selectedNodeIdRef.current === undefined ? {} : { selectedNodeId: selectedNodeIdRef.current }),
        });
        return;
      }
      overlayRef.current?.disconnect();
      activeDocument = iframeDocument;
      overlayRef.current = installStudioPreviewOverlay({
        iframe,
        iframeDocument,
        slideId,
        sectionGap,
        semanticCanvas,
        ...(selectedNodeIdRef.current === undefined ? {} : { selectedNodeId: selectedNodeIdRef.current }),
        onSelectNode: (nodeId) => callbacks.current.onSelectNode(nodeId),
        onReorderNode: (sourceNodeId, targetNodeId) => callbacks.current.onReorderNode(sourceNodeId, targetNodeId),
        onSectionGapChange: (gap) => callbacks.current.onSectionGapChange(gap),
        onSetStyle: (nodeId, nextStyle) => callbacks.current.onSetStyle(nodeId, nextStyle),
        onSetText: (nodeId, text) => {
          callbacks.current.onSetText(nodeId, text);
          if (pendingSrcDoc.current !== undefined) setCommittedSrcDoc(pendingSrcDoc.current);
        },
        readStyle: (nodeId) => callbacks.current.readStyle(nodeId),
        persistMeasure: (nodeId, kind) => callbacks.current.persistMeasure(nodeId, kind),
        persistFreeform: (nodeId) => callbacks.current.persistFreeform(nodeId),
        readParentId: (nodeId) => callbacks.current.readParentId(nodeId),
      });
      const slide =
        iframeDocument.getElementById(`preview-${slideId}`)?.querySelector<HTMLElement>(".slide") ??
        iframeDocument.querySelector<HTMLElement>(".slide");
      if (slide) {
        callbacks.current.onOverlayRects?.(
          collectOverlayRects(Array.from(iframeDocument.querySelectorAll<HTMLElement>("[data-node-id]")), slide),
          { width: slide.offsetWidth, height: slide.offsetHeight },
        );
      }
    };
    iframe.addEventListener("load", connect);
    connect();
    return () => {
      iframe.removeEventListener("load", connect);
      overlayRef.current?.disconnect();
      overlayRef.current = undefined;
    };
  }, [committedSrcDoc, sectionGap, semanticCanvas, slideId]);
  useEffect(() => {
    overlayRef.current?.sync({
      sectionGap,
      slideId,
      ...(selectedNodeId === undefined ? {} : { selectedNodeId }),
    });
  }, [committedSrcDoc, sectionGap, selectedNodeId, slideId]);
  if (committedSrcDoc)
    return (
      <iframe
        ref={frame}
        className="studio-preview-frame"
        srcDoc={committedSrcDoc}
        title={title}
        sandbox="allow-same-origin"
        referrerPolicy="no-referrer"
      />
    );
  const message =
    error ??
    (compile.status === "unavailable"
      ? compile.message
      : compile.status === "failed"
        ? compile.failure.message
        : compile.status === "network-error"
          ? compile.message
          : "The real HTML preview will appear when the compiler finishes.");
  return (
    <div className="studio-empty" role="status">
      <span className="studio-compiler-mark" aria-hidden="true">
        <span />
      </span>
      <strong>{compile.status === "unavailable" ? "Start the local compiler" : "Preparing compiler preview"}</strong>
      <p>{message}</p>
      {compile.status === "unavailable" ? (
        <code>pnpm website:dev</code>
      ) : (
        <span className="studio-spinner" aria-hidden="true" />
      )}
    </div>
  );
}

interface SemanticInspectorProps {
  readonly document: DeckSpec;
  readonly slide: DeckSpecNode;
  readonly selection: StudioSelection;
  readonly persistParentId?: string;
  readonly placementPriorStyle?: Readonly<Record<string, unknown>>;
  readonly onReturnToFlow: (nodeId: string) => void;
  readonly onSelect: (selection: StudioSelection) => void;
  readonly onPatch: (patch: ReturnType<typeof createStudioPatch>) => void;
  readonly onToast: (message: string) => void;
  readonly sourceWriteback: ReactNode;
}

function SemanticInspector({
  document,
  slide,
  selection,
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
  const textNodes = editableTextNodes(document, slide.id).filter(isPrimaryEditableText);
  const headerNodes = textNodes.filter((node) => node.id.includes("--header--"));
  const metrics = metricCards(document, slide.id);
  const selectedMetric = selection ? metricCardForNode(document, slide.id, selection.nodeId) : undefined;
  const selectedHeaderNode = selection ? headerNodes.find((node) => node.id === selection.nodeId) : undefined;
  const contextualSelection = selectedMetric !== undefined || selectedHeaderNode !== undefined;
  const inspectorTitle = selectedMetric
    ? editableLabel(selectedMetric.id.replace(`${slide.id}--metric-`, ""))
    : selectedHeaderNode
      ? editableLabel(selectedHeaderNode.id)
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

  return (
    <aside className="inspector" aria-label="Semantic selection inspector">
      <div className="inspector-header">
        <div>
          <span className="inspector-kicker">{kicker}</span>
          <h3>{inspectorTitle}</h3>
        </div>
      </div>
      <div className="inspector-body inspector-scroll">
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
        {!selectedMetric ? (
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
        {!selectedHeaderNode ? (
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
        {!contextualSelection ? (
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
