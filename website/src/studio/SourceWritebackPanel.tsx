import type { DeckPatch, DeckSpec, SourceMapSpec } from "@pptx-ui/core";
import { Check, Code2, FileDiff, ShieldAlert, X } from "lucide-react";
import { useEffect, useMemo, useRef, useState, type RefObject } from "react";
import { createSetTextPatch } from "./patches";
import { generatedTsxReasonForPatch } from "./verbs";
import type { SourceWritebackAnalysis, SourceWritebackPreview, SourceWritebackRequest, StudioClient } from "./client";

export interface PendingSourceEdit {
  readonly document: DeckSpec;
  readonly patch: DeckPatch;
  readonly resultRevision: string;
}

type CapabilityState =
  | Readonly<{ kind: "checking"; location: string }>
  | Readonly<{ kind: "none" }>
  | Readonly<{
      kind: "supported";
      analysis: Extract<SourceWritebackAnalysis, { supported: true }>;
      location: string;
      canPreview: boolean;
    }>
  | Readonly<{ kind: "unsupported"; reason: string; explanation: string }>;

interface PreparedPreview {
  readonly data: Extract<SourceWritebackPreview, { supported: true }>;
  readonly semanticRevision: string;
}

function targetIds(patch: DeckPatch): ReadonlySet<string> {
  return new Set(
    patch.operations.map((operation) => (operation.type === "insert-child" ? operation.parentId : operation.targetId)),
  );
}

function mappedLocation(
  sourceMap: SourceMapSpec,
  nodeId: string,
): { readonly file: string; readonly line: number } | undefined {
  const entry = sourceMap.sources[nodeId];
  const location = entry?.invocation ?? entry?.authored;
  return location ? { file: location.file, line: location.startLine } : undefined;
}

const generatedTsxCopy: Readonly<Record<"ABSOLUTE_GEOMETRY" | "STYLE_OBJECT" | "RETURN_TO_FLOW", string>> = {
  ABSOLUTE_GEOMETRY: "Placed left/top/width/height stay in DeckSpec. Download generated TSX if you need source.",
  STYLE_OBJECT: "Object style writes stay in DeckSpec until a literal style adapter exists.",
  RETURN_TO_FLOW: "Restored style is not a Metric Grid field. Download generated TSX if you need source.",
};

function requestForSelection(
  document: DeckSpec,
  sourceMap: SourceMapSpec,
  nodeId: string,
  pending: PendingSourceEdit | undefined,
): { readonly request?: SourceWritebackRequest; readonly canPreview: boolean; readonly refusal?: string } {
  if (pending && targetIds(pending.patch).has(nodeId)) {
    const generated = generatedTsxReasonForPatch(pending.patch);
    if (generated) return { canPreview: false, refusal: generated };
    if (
      pending.resultRevision !== document.provenance.revision ||
      pending.document.provenance.revision !== sourceMap.deckRevision ||
      pending.patch.baseRevision !== sourceMap.deckRevision
    ) {
      return { canPreview: false, refusal: "REVISION_MISMATCH" };
    }
    return { request: { document: pending.document, sourceMap, patch: pending.patch }, canPreview: true };
  }
  if (document.provenance.revision !== sourceMap.deckRevision) {
    return { canPreview: false, refusal: "REVISION_MISMATCH" };
  }
  const value = document.data[nodeId];
  if (typeof value !== "string" && typeof value !== "number") {
    return { canPreview: false, refusal: "UNSUPPORTED_OPERATION" };
  }
  return {
    request: {
      document,
      sourceMap,
      patch: createSetTextPatch(document, nodeId, String(value), `Check source capability for ${nodeId}`),
    },
    canPreview: false,
  };
}

export function SourceWritebackPanel({
  client,
  compileVerified,
  document,
  onApplied,
  onToast,
  pending,
  selectionNodeId,
  sourceMap,
}: {
  readonly client?: StudioClient;
  readonly compileVerified: boolean;
  readonly document: DeckSpec;
  readonly onApplied: () => void;
  readonly onToast: (message: string) => void;
  readonly pending?: PendingSourceEdit;
  readonly selectionNodeId?: string;
  readonly sourceMap?: SourceMapSpec;
}) {
  const [capability, setCapability] = useState<CapabilityState>({ kind: "none" });
  const [preview, setPreview] = useState<PreparedPreview>();
  const [previewing, setPreviewing] = useState(false);
  const [applying, setApplying] = useState(false);
  const previewTrigger = useRef<HTMLButtonElement>(null);
  const documentRevision = useRef(document.provenance.revision);
  documentRevision.current = document.provenance.revision;
  const location = useMemo(
    () => (sourceMap && selectionNodeId ? mappedLocation(sourceMap, selectionNodeId) : undefined),
    [selectionNodeId, sourceMap],
  );
  const input = useMemo(() => {
    if (!sourceMap || !selectionNodeId || !location) return undefined;
    return requestForSelection(document, sourceMap, selectionNodeId, pending);
  }, [document, location, pending, selectionNodeId, sourceMap]);

  useEffect(() => {
    if (!sourceMap || !selectionNodeId || !location) {
      setCapability({ kind: "none" });
      return;
    }
    if (!client) {
      setCapability({
        kind: "unsupported",
        reason: "LOCAL_SERVICE_UNAVAILABLE",
        explanation: "Start the local Studio service to inspect mapped source.",
      });
      return;
    }
    if (input?.refusal) {
      const generated =
        input.refusal === "ABSOLUTE_GEOMETRY" || input.refusal === "STYLE_OBJECT" || input.refusal === "RETURN_TO_FLOW"
          ? generatedTsxCopy[input.refusal]
          : undefined;
      setCapability({
        kind: "unsupported",
        reason: input.refusal,
        explanation:
          generated ??
          "The source sidecar does not match this semantic revision. Rebuild the source map before write-back.",
      });
      return;
    }
    if (!input?.request) {
      setCapability({
        kind: "unsupported",
        reason: "UNSUPPORTED_OPERATION",
        explanation: "Select a mapped editable text node or make a supported semantic edit.",
      });
      return;
    }
    const controller = new AbortController();
    const label = `${location.file}:${location.line}`;
    setCapability({ kind: "checking", location: label });
    void client
      .analyzeSourceWriteback(input.request, { signal: controller.signal })
      .then((analysis) => {
        if (controller.signal.aborted) return;
        if (analysis.supported)
          setCapability({ kind: "supported", analysis, location: label, canPreview: input.canPreview });
        else setCapability({ kind: "unsupported", reason: analysis.reason, explanation: analysis.explanation });
      })
      .catch((error: unknown) => {
        if (controller.signal.aborted) return;
        setCapability({
          kind: "unsupported",
          reason: "SOURCE_SERVICE_ERROR",
          explanation: error instanceof Error ? error.message : "Source capability could not be checked.",
        });
      });
    return () => controller.abort();
  }, [client, input, location, selectionNodeId, sourceMap]);

  useEffect(() => {
    if (preview && preview.semanticRevision !== document.provenance.revision) setPreview(undefined);
  }, [document.provenance.revision, preview]);

  const openPreview = async () => {
    if (!client || !input?.request || !input.canPreview || previewing) return;
    const semanticRevision = document.provenance.revision;
    setPreviewing(true);
    try {
      const result = await client.previewSourceWriteback(input.request);
      if (!result.supported) {
        setCapability({ kind: "unsupported", reason: result.reason, explanation: result.explanation });
        return;
      }
      if (documentRevision.current === semanticRevision) setPreview({ data: result, semanticRevision });
    } catch (error) {
      setCapability({
        kind: "unsupported",
        reason: "SOURCE_SERVICE_ERROR",
        explanation: error instanceof Error ? error.message : "Source diff could not be prepared.",
      });
    } finally {
      setPreviewing(false);
    }
  };

  const finish = async (confirmed: boolean) => {
    if (!client || !preview || applying) return;
    if (preview.semanticRevision !== documentRevision.current) {
      setPreview(undefined);
      onToast("Source diff expired because the semantic revision changed. Preview the current edit again.");
      return;
    }
    setApplying(true);
    try {
      const result = await client.applySourceWriteback(preview.data.token, confirmed);
      setPreview(undefined);
      if (!confirmed) {
        onToast("Source write-back cancelled. Your presentation edit is unchanged.");
        return;
      }
      if (!result.applied) {
        if ("cancelled" in result) {
          onToast("Source write-back cancelled. Your presentation edit is unchanged.");
          return;
        }
        setCapability({ kind: "unsupported", reason: result.reason, explanation: result.explanation });
        onToast(result.explanation);
        return;
      }
      onApplied();
      onToast(
        compileVerified
          ? `Source applied. Semantic revision ${document.provenance.revision.slice(0, 12)} is compiler-verified.`
          : `Source applied. The compiler is verifying semantic revision ${document.provenance.revision.slice(0, 12)}.`,
      );
    } catch (error) {
      setPreview(undefined);
      const explanation =
        error instanceof Error ? error.message : "Source write-back failed; the original file was preserved.";
      setCapability({ kind: "unsupported", reason: "SOURCE_SERVICE_ERROR", explanation });
      onToast(explanation);
    } finally {
      setApplying(false);
    }
  };

  return (
    <>
      <section className="inspector-group source-writeback" aria-labelledby="source-writeback-label">
        <div className="inspector-section-heading">
          <span className="inspector-label" id="source-writeback-label">
            Source sync
          </span>
          <Code2 aria-hidden="true" />
        </div>
        {capability.kind === "none" ? (
          <div className="source-capability is-neutral">
            <ShieldAlert aria-hidden="true" />
            <span>
              <strong>No source file is linked.</strong>
              <small>Structured data and generated React remain available.</small>
            </span>
          </div>
        ) : null}
        {capability.kind === "checking" ? (
          <div className="source-capability is-checking" role="status">
            <span className="studio-spinner" aria-hidden="true" />
            <span>
              <strong>Checking mapped source…</strong>
              <small>{capability.location}</small>
            </span>
          </div>
        ) : null}
        {capability.kind === "supported" ? (
          <div className="source-capability is-supported" role="status">
            <Check aria-hidden="true" />
            <span>
              <strong>
                Can write back to <code>{capability.location}</code>
              </strong>
              <small>
                {capability.canPreview
                  ? capability.analysis.explanation
                  : "Literal capability verified. Make an edit to preview its exact diff."}
              </small>
            </span>
          </div>
        ) : null}
        {capability.kind === "unsupported" ? (
          <div className="source-capability is-unsupported" role="status">
            <ShieldAlert aria-hidden="true" />
            <span>
              <strong>
                Generated TSX only — <code>{capability.reason}</code>
              </strong>
              <small>{capability.explanation}</small>
            </span>
          </div>
        ) : null}
        <button
          ref={previewTrigger}
          className="compact-action source-preview-button"
          type="button"
          disabled={capability.kind !== "supported" || !capability.canPreview || previewing}
          onClick={() => void openPreview()}
        >
          <FileDiff aria-hidden="true" /> {previewing ? "Preparing diff…" : "Preview source diff"}
        </button>
      </section>
      {preview ? (
        <SourceDiffDialog
          applying={applying}
          preview={preview.data}
          returnFocusRef={previewTrigger}
          onCancel={() => void finish(false)}
          onConfirm={() => void finish(true)}
        />
      ) : null}
    </>
  );
}

function SourceDiffDialog({
  applying,
  onCancel,
  onConfirm,
  preview,
  returnFocusRef,
}: {
  readonly applying: boolean;
  readonly onCancel: () => void;
  readonly onConfirm: () => void;
  readonly preview: Extract<SourceWritebackPreview, { supported: true }>;
  readonly returnFocusRef: RefObject<HTMLElement | null>;
}) {
  const modal = useRef<HTMLDialogElement>(null);
  const panel = useRef<HTMLElement>(null);
  const cancel = useRef<HTMLButtonElement>(null);
  const applyingRef = useRef(applying);
  const onCancelRef = useRef(onCancel);
  useEffect(() => {
    applyingRef.current = applying;
    onCancelRef.current = onCancel;
  }, [applying, onCancel]);
  useEffect(() => {
    if (modal.current && typeof modal.current.showModal === "function" && !modal.current.open)
      modal.current.showModal();
    else modal.current?.setAttribute("open", "");
    cancel.current?.focus();
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape" && !applyingRef.current) {
        event.preventDefault();
        onCancelRef.current();
        return;
      }
      if (event.key !== "Tab" || !panel.current) return;
      const items = Array.from(
        panel.current.querySelectorAll<HTMLElement>('button:not(:disabled), [href], [tabindex]:not([tabindex="-1"])'),
      );
      const first = items[0];
      const last = items.at(-1);
      if (!first || !last) return;
      if (event.shiftKey && globalThis.document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && globalThis.document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    };
    globalThis.document.addEventListener("keydown", onKeyDown);
    return () => {
      globalThis.document.removeEventListener("keydown", onKeyDown);
      if (modal.current?.open && typeof modal.current.close === "function") modal.current.close();
      else modal.current?.removeAttribute("open");
      returnFocusRef.current?.focus();
    };
  }, [returnFocusRef]);

  return (
    <dialog
      ref={modal}
      className="studio-dialog-backdrop"
      aria-labelledby="source-diff-title"
      aria-describedby="source-diff-description"
      onCancel={(event) => {
        event.preventDefault();
        if (!applying) onCancel();
      }}
    >
      <section ref={panel} className="studio-dialog source-diff-dialog">
        <div className="studio-dialog-head">
          <span>
            <FileDiff aria-hidden="true" />
          </span>
          <div>
            <strong id="source-diff-title">Apply source diff?</strong>
            <p id="source-diff-description">
              Only the displayed literal edits in {preview.file} will be written. The server will recheck the file hash
              and roll back if validation fails.
            </p>
          </div>
          <button
            className="icon-button"
            type="button"
            aria-label="Cancel source write-back"
            disabled={applying}
            onClick={onCancel}
          >
            <X aria-hidden="true" />
          </button>
        </div>
        <pre className="source-diff" aria-label={`Source diff for ${preview.file}`}>
          <code>{preview.diff}</code>
        </pre>
        <p className="source-diff-note">
          <ShieldAlert aria-hidden="true" /> The browser supplied no path. This one-use confirmation is bound to the
          mapped file and its current SHA-256 hash.
        </p>
        <div className="studio-dialog-actions">
          <button
            ref={cancel}
            className="button button-quiet button-editor"
            type="button"
            disabled={applying}
            onClick={onCancel}
          >
            Cancel, keep edit
          </button>
          <button className="button button-dark button-editor" type="button" disabled={applying} onClick={onConfirm}>
            {applying ? "Validating source…" : "Apply displayed diff"}
          </button>
        </div>
      </section>
    </dialog>
  );
}
