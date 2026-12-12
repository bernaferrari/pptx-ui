import type { DeckPatch, DeckSpec } from "@pptx-ui/core";
import type { StudioTarget } from "pptx-ui/studio-protocol";
import { useCallback, useEffect, useMemo, useReducer, useRef } from "react";
import type { StudioClient } from "./client";
import { createStudioState, studioReducer, type StudioSelection, type StudioState } from "./state";

export interface StudioController {
  readonly state: StudioState;
  readonly openDocument: (document: DeckSpec, target: StudioTarget) => void;
  readonly select: (selection: StudioSelection) => void;
  readonly applyPatch: (patch: DeckPatch) => void;
  readonly undo: () => void;
  readonly redo: () => void;
  readonly setTarget: (target: StudioTarget) => void;
}

export interface UseStudioControllerOptions {
  readonly client?: StudioClient;
  readonly compileDelayMs?: number;
  readonly initialTarget?: StudioTarget;
}

let requestSequence = 0;
let documentSequence = 0;

function nextRequestId(): string {
  requestSequence += 1;
  return `website:${Date.now().toString(36)}:${requestSequence.toString(36)}`;
}

function nextDocumentKey(): string {
  documentSequence += 1;
  return `website_${Date.now().toString(36)}_${documentSequence.toString(36)}`;
}

export function useStudioController(document: DeckSpec, options: UseStudioControllerOptions = {}): StudioController {
  const [state, dispatch] = useReducer(studioReducer, undefined, () =>
    createStudioState(document, options.initialTarget),
  );
  const documentKeyRef = useRef(nextDocumentKey());
  const documentKey = documentKeyRef.current;
  const client = options.client;
  const compileDelayMs = options.compileDelayMs ?? 320;

  useEffect(() => {
    if (!client) {
      dispatch({ type: "compiler-unavailable", message: "Start the local compiler to render and export this deck." });
      return;
    }

    const controller = new AbortController();
    const requestId = nextRequestId();
    const sourceRevision = state.document.provenance.revision;
    const target = state.target;
    dispatch({ type: "compile-queued", requestId, sourceRevision, target });
    const timeoutId = globalThis.setTimeout(() => {
      dispatch({ type: "compile-started", requestId });
      void client
        .compile(state.document, target, { signal: controller.signal, documentKey })
        .then((response) => {
          if (response.ok) dispatch({ type: "compile-succeeded", requestId, response });
          else dispatch({ type: "compile-failed", requestId, failure: response });
        })
        .catch((error: unknown) => {
          if (controller.signal.aborted) return;
          const message = error instanceof Error ? error.message : "The local compiler request failed.";
          dispatch({ type: "compile-network-error", requestId, message });
        });
    }, compileDelayMs);

    return () => {
      globalThis.clearTimeout(timeoutId);
      controller.abort();
    };
  }, [client, compileDelayMs, documentKey, state.document, state.target]);

  const openDocument = useCallback((nextDocument: DeckSpec, target: StudioTarget) => {
    documentKeyRef.current = nextDocumentKey();
    dispatch({ type: "open-document", document: nextDocument, target });
  }, []);
  const select = useCallback((selection: StudioSelection) => dispatch({ type: "select", selection }), []);
  const applyPatch = useCallback((patch: DeckPatch) => dispatch({ type: "apply-patch", patch }), []);
  const undo = useCallback(() => dispatch({ type: "undo" }), []);
  const redo = useCallback(() => dispatch({ type: "redo" }), []);
  const setTarget = useCallback((target: StudioTarget) => dispatch({ type: "set-target", target }), []);

  return useMemo(
    () => ({ state, openDocument, select, applyPatch, undo, redo, setTarget }),
    [applyPatch, openDocument, redo, select, setTarget, state, undo],
  );
}
