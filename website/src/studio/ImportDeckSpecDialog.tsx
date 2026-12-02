import { FileJson2, X } from "lucide-react";
import { useEffect, useRef, type RefObject } from "react";
import { formatArtifactBytes } from "./artifacts";
import type { DeckSpecImportSummary } from "./deckspec-import";

export function ImportDeckSpecDialog({
  diagnosticCount,
  onCancel,
  onConfirm,
  returnFocusRef,
  summary,
}: {
  readonly diagnosticCount?: number;
  readonly onCancel: () => void;
  readonly onConfirm: () => void;
  readonly returnFocusRef?: RefObject<HTMLElement | null>;
  readonly summary: DeckSpecImportSummary;
}) {
  const cancel = useRef<HTMLButtonElement>(null);
  const modal = useRef<HTMLDialogElement>(null);
  const dialog = useRef<HTMLElement>(null);
  useEffect(() => {
    const previousFocus = document.activeElement instanceof HTMLElement ? document.activeElement : undefined;
    if (modal.current && typeof modal.current.showModal === "function" && !modal.current.open)
      modal.current.showModal();
    else modal.current?.setAttribute("open", "");
    cancel.current?.focus();
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        onCancel();
        return;
      }
      if (event.key !== "Tab" || !dialog.current) return;
      const focusable = Array.from(
        dialog.current.querySelectorAll<HTMLElement>(
          'button:not(:disabled), [href], input:not(:disabled), [tabindex]:not([tabindex="-1"])',
        ),
      );
      const first = focusable[0];
      const last = focusable.at(-1);
      if (!first || !last) return;
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    };
    document.addEventListener("keydown", onKeyDown);
    return () => {
      document.removeEventListener("keydown", onKeyDown);
      if (modal.current?.open && typeof modal.current.close === "function") modal.current.close();
      else modal.current?.removeAttribute("open");
      (returnFocusRef?.current ?? previousFocus)?.focus();
    };
  }, [onCancel, returnFocusRef]);
  return (
    <dialog
      ref={modal}
      className="studio-dialog-backdrop"
      aria-labelledby="deckspec-import-title"
      aria-describedby="deckspec-import-description"
      onCancel={(event) => {
        event.preventDefault();
        onCancel();
      }}
    >
      <section ref={dialog} className="studio-dialog">
        <div className="studio-dialog-head">
          <span>
            <FileJson2 aria-hidden="true" />
          </span>
          <div>
            <strong id="deckspec-import-title">Open presentation source?</strong>
            <p id="deckspec-import-description">
              This creates a new local draft. Your current presentation stays untouched until you confirm.
            </p>
          </div>
          <button
            ref={cancel}
            className="icon-button"
            type="button"
            aria-label="Cancel source import"
            onClick={onCancel}
          >
            <X aria-hidden="true" />
          </button>
        </div>
        <dl className="import-summary">
          <div>
            <dt>File</dt>
            <dd>{summary.fileName}</dd>
          </div>
          <div>
            <dt>Semantic content</dt>
            <dd>
              {summary.slideCount} slides · {summary.nodeCount} nodes
            </dd>
          </div>
          <div>
            <dt>Target</dt>
            <dd>{summary.target}</dd>
          </div>
          <div>
            <dt>Size</dt>
            <dd>{formatArtifactBytes(summary.fileBytes)}</dd>
          </div>
          <div>
            <dt>Revision</dt>
            <dd>
              <code>{summary.revision}</code>
            </dd>
          </div>
          <div>
            <dt>Compiler check</dt>
            <dd>
              {diagnosticCount === undefined
                ? "Not checked—the local compiler is unavailable"
                : `${diagnosticCount} diagnostic${diagnosticCount === 1 ? "" : "s"}`}
            </dd>
          </div>
        </dl>
        <p className="import-tier">
          <strong>Source files reopen exactly.</strong> PowerPoints made here do too. Other PowerPoint files can be used
          as templates, with unsupported objects preserved in the exported copy.
        </p>
        <div className="studio-dialog-actions">
          <button className="button button-quiet button-editor" type="button" onClick={onCancel}>
            Keep current draft
          </button>
          <button className="button button-dark button-editor" type="button" onClick={onConfirm}>
            Open as new draft
          </button>
        </div>
      </section>
    </dialog>
  );
}
