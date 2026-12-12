import { applyDeckPatch, type DeckPatch, type DeckSpec } from "@pptx-ui/core";
import { type StudioCompileFailure, type StudioCompileSuccess, type StudioTarget } from "pptx-ui/studio-protocol";
import { nearestSurvivingNodeId, nodeById } from "./selectors";

export type StudioSelection =
  | Readonly<{
      nodeId: string;
      kind: "node" | "slide";
    }>
  | undefined;

export type StudioCompileState =
  | Readonly<{ status: "unavailable"; message: string }>
  | Readonly<{ status: "idle" }>
  | Readonly<{ status: "queued"; requestId: string; sourceRevision: string; target: StudioTarget }>
  | Readonly<{ status: "running"; requestId: string; sourceRevision: string; target: StudioTarget }>
  | Readonly<{ status: "ready"; run: StudioCompileSuccess }>
  | Readonly<{ status: "stale"; run: StudioCompileSuccess; sourceRevision: string; target: StudioTarget }>
  | Readonly<{ status: "failed"; failure: StudioCompileFailure }>
  | Readonly<{ status: "network-error"; message: string }>;

export interface StudioState {
  readonly document: DeckSpec;
  readonly target: StudioTarget;
  readonly selection: StudioSelection;
  readonly undo: readonly DeckPatch[];
  readonly redo: readonly DeckPatch[];
  readonly compile: StudioCompileState;
  readonly currentRun?: StudioCompileSuccess;
}

export type StudioAction =
  | Readonly<{ type: "open-document"; document: DeckSpec; target: StudioTarget }>
  | Readonly<{ type: "select"; selection: StudioSelection }>
  | Readonly<{ type: "apply-patch"; patch: DeckPatch }>
  | Readonly<{ type: "undo" }>
  | Readonly<{ type: "redo" }>
  | Readonly<{ type: "set-target"; target: StudioTarget }>
  | Readonly<{ type: "compiler-unavailable"; message: string }>
  | Readonly<{ type: "compile-queued"; requestId: string; sourceRevision: string; target: StudioTarget }>
  | Readonly<{ type: "compile-started"; requestId: string }>
  | Readonly<{ type: "compile-succeeded"; requestId: string; response: StudioCompileSuccess }>
  | Readonly<{ type: "compile-failed"; requestId: string; failure: StudioCompileFailure }>
  | Readonly<{ type: "compile-network-error"; requestId: string; message: string }>;

export function createStudioState(document: DeckSpec, target: StudioTarget = "wide"): StudioState {
  return Object.freeze({
    document,
    target,
    selection: undefined,
    undo: Object.freeze([]),
    redo: Object.freeze([]),
    compile: Object.freeze({ status: "idle" }),
  });
}

function validSelection(document: DeckSpec, selection: StudioSelection): StudioSelection {
  if (!selection) return undefined;
  const node = nodeById(document, selection.nodeId);
  if (!node) return undefined;
  return Object.freeze({ nodeId: node.id, kind: node.type === "slide" ? "slide" : selection.kind });
}

function selectionAfterDocumentChange(previous: StudioState, nextDocument: DeckSpec): StudioSelection {
  if (!previous.selection) return undefined;
  const survivingId = nearestSurvivingNodeId(previous.document, nextDocument, previous.selection.nodeId);
  if (!survivingId) return undefined;
  const node = nodeById(nextDocument, survivingId);
  if (!node) return undefined;
  return Object.freeze({ nodeId: survivingId, kind: node.type === "slide" ? "slide" : "node" });
}

function staleCompile(previous: StudioState, document: DeckSpec, target: StudioTarget): StudioCompileState {
  const run = previous.currentRun;
  if (run) return Object.freeze({ status: "stale", run, sourceRevision: document.provenance.revision, target });
  return Object.freeze({ status: "idle" });
}

function matchesPendingRequest(state: StudioState, requestId: string): boolean {
  return (
    (state.compile.status === "queued" || state.compile.status === "running") && state.compile.requestId === requestId
  );
}

export function studioReducer(state: StudioState, action: StudioAction): StudioState {
  if (action.type === "open-document") return createStudioState(action.document, action.target);

  if (action.type === "select")
    return Object.freeze({ ...state, selection: validSelection(state.document, action.selection) });

  if (action.type === "apply-patch") {
    const applied = applyDeckPatch(state.document, action.patch);
    return Object.freeze({
      ...state,
      document: applied.document,
      selection: selectionAfterDocumentChange(state, applied.document),
      undo: Object.freeze([...state.undo, applied.inverse].slice(-100)),
      redo: Object.freeze([]),
      compile: staleCompile(state, applied.document, state.target),
    });
  }

  if (action.type === "undo") {
    const patch = state.undo.at(-1);
    if (!patch) return state;
    const applied = applyDeckPatch(state.document, patch);
    return Object.freeze({
      ...state,
      document: applied.document,
      selection: selectionAfterDocumentChange(state, applied.document),
      undo: Object.freeze(state.undo.slice(0, -1)),
      redo: Object.freeze([...state.redo, applied.inverse].slice(-100)),
      compile: staleCompile(state, applied.document, state.target),
    });
  }

  if (action.type === "redo") {
    const patch = state.redo.at(-1);
    if (!patch) return state;
    const applied = applyDeckPatch(state.document, patch);
    return Object.freeze({
      ...state,
      document: applied.document,
      selection: selectionAfterDocumentChange(state, applied.document),
      undo: Object.freeze([...state.undo, applied.inverse].slice(-100)),
      redo: Object.freeze(state.redo.slice(0, -1)),
      compile: staleCompile(state, applied.document, state.target),
    });
  }

  if (action.type === "set-target") {
    if (action.target === state.target) return state;
    return Object.freeze({
      ...state,
      target: action.target,
      compile: staleCompile(state, state.document, action.target),
    });
  }

  if (action.type === "compiler-unavailable") {
    return Object.freeze({ ...state, compile: Object.freeze({ status: "unavailable", message: action.message }) });
  }

  if (action.type === "compile-queued") {
    if (action.sourceRevision !== state.document.provenance.revision || action.target !== state.target) return state;
    return Object.freeze({
      ...state,
      compile: Object.freeze({
        status: "queued",
        requestId: action.requestId,
        sourceRevision: action.sourceRevision,
        target: action.target,
      }),
    });
  }

  if (action.type === "compile-started") {
    if (state.compile.status !== "queued" || state.compile.requestId !== action.requestId) return state;
    return Object.freeze({ ...state, compile: Object.freeze({ ...state.compile, status: "running" }) });
  }

  if (action.type === "compile-succeeded") {
    if (!matchesPendingRequest(state, action.requestId)) return state;
    if (
      action.response.sourceRevision !== state.document.provenance.revision ||
      action.response.target !== state.target
    )
      return state;
    return Object.freeze({
      ...state,
      compile: Object.freeze({ status: "ready", run: action.response }),
      currentRun: action.response,
    });
  }

  if (action.type === "compile-failed") {
    if (!matchesPendingRequest(state, action.requestId)) return state;
    if (
      action.failure.sourceRevision !== undefined &&
      action.failure.sourceRevision !== state.document.provenance.revision
    )
      return state;
    return Object.freeze({ ...state, compile: Object.freeze({ status: "failed", failure: action.failure }) });
  }

  if (!matchesPendingRequest(state, action.requestId)) return state;
  return Object.freeze({ ...state, compile: Object.freeze({ status: "network-error", message: action.message }) });
}
