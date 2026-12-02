import { Clock3, Database, Trash2, X } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import type { StoredStudioDraftV1 } from "./drafts";
import type { DraftConflict, DraftSaveState } from "./draft-controller";

function saveLabel(state: DraftSaveState): string {
  if (state.status === "loading") return "Drafts";
  if (state.status === "saving") return "Saving…";
  if (state.status === "saved") return "Saved";
  if (state.status === "error") return "Save issue";
  return "Drafts";
}

function updatedLabel(value: string): string {
  return new Intl.DateTimeFormat(undefined, { dateStyle: "medium", timeStyle: "short" }).format(new Date(value));
}

export interface DraftMenuProps {
  readonly activeDraftId?: string;
  readonly drafts: readonly StoredStudioDraftV1[];
  readonly saveState: DraftSaveState;
  readonly onDeleteAll: () => void;
  readonly onRestore: (id: string) => void;
}

export function DraftMenu({ activeDraftId, drafts, onDeleteAll, onRestore, saveState }: DraftMenuProps) {
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const close = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    if (open) close.current?.focus();
  }, [open]);
  const dismiss = useCallback((restoreFocus = true) => {
    setOpen(false);
    if (restoreFocus) queueMicrotask(() => trigger.current?.focus());
  }, []);
  useEffect(() => {
    if (!open) return undefined;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      dismiss();
    };
    const onPointerDown = (event: PointerEvent) => {
      if (event.target instanceof Node && !root.current?.contains(event.target)) dismiss(false);
    };
    document.addEventListener("keydown", onKeyDown);
    document.addEventListener("pointerdown", onPointerDown);
    return () => {
      document.removeEventListener("keydown", onKeyDown);
      document.removeEventListener("pointerdown", onPointerDown);
    };
  }, [dismiss, open]);
  return (
    <div ref={root} className="draft-menu">
      <button
        ref={trigger}
        className="icon-button"
        type="button"
        aria-label={saveLabel(saveState)}
        title={saveLabel(saveState)}
        aria-expanded={open}
        aria-controls="draft-panel"
        onClick={() => setOpen((value) => !value)}
      >
        <Database aria-hidden="true" />
        <span className="visually-hidden">{saveLabel(saveState)}</span>
      </button>
      {open ? (
        <section id="draft-panel" className="draft-panel" aria-label="Local drafts">
          <div className="artifact-panel-head">
            <div>
              <strong>Local drafts</strong>
              <span>Only editable presentation source is saved here—never export files or access tokens.</span>
            </div>
            <button
              ref={close}
              className="icon-button"
              type="button"
              aria-label="Close local drafts"
              onClick={() => dismiss()}
            >
              <X aria-hidden="true" />
            </button>
          </div>
          {saveState.status === "error" ? (
            <p className="draft-error" role="status">
              {saveState.message}
            </p>
          ) : null}
          <div className="draft-list">
            {drafts.length > 0 ? (
              drafts.map((draft) => (
                <button
                  key={draft.id}
                  className="draft-row"
                  type="button"
                  aria-current={draft.id === activeDraftId ? "true" : undefined}
                  onClick={() => {
                    onRestore(draft.id);
                    dismiss();
                  }}
                >
                  <span>
                    <strong>{draft.name}</strong>
                    <small>
                      <Clock3 aria-hidden="true" /> {updatedLabel(draft.updatedAt)}
                    </small>
                  </span>
                  <code>
                    {draft.target} · {draft.document.provenance.revision.slice(0, 12)}
                  </code>
                </button>
              ))
            ) : (
              <div className="draft-empty">
                <strong>No saved drafts yet.</strong>
                <p>Your first semantic edit will create one automatically.</p>
              </div>
            )}
          </div>
          {drafts.length > 0 ? (
            <button className="draft-delete-all" type="button" onClick={onDeleteAll}>
              <Trash2 aria-hidden="true" /> Delete all local drafts
            </button>
          ) : null}
        </section>
      ) : null}
    </div>
  );
}

export function DraftConflictBanner({
  conflict,
  onOpenAsCopy,
  onReload,
}: {
  readonly conflict: DraftConflict;
  readonly onOpenAsCopy: () => void;
  readonly onReload: () => void;
}) {
  return (
    <section className="draft-conflict" aria-labelledby="draft-conflict-title">
      <div>
        <strong id="draft-conflict-title">This draft changed in another tab.</strong>
        <p>Nothing was overwritten. Reload the saved revision, or keep this tab’s work as a separate copy.</p>
        <code>
          {conflict.remoteRevision.slice(0, 16)} · {updatedLabel(conflict.remoteUpdatedAt)}
        </code>
      </div>
      <div>
        <button className="button button-quiet button-editor" type="button" onClick={onOpenAsCopy}>
          Open mine as a copy
        </button>
        <button className="button button-dark button-editor" type="button" onClick={onReload}>
          Reload saved draft
        </button>
      </div>
    </section>
  );
}
