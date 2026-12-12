import type { StudioArtifactKind, StudioCompileSuccess } from "pptx-ui/studio-protocol";
import { Download, PackageOpen, X } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import { artifactLabels, formatArtifactBytes } from "./artifacts";

export interface ArtifactMenuProps {
  readonly currentRun?: StudioCompileSuccess;
  readonly readyRun?: StudioCompileSuccess;
  readonly downloading?: StudioArtifactKind;
  readonly disabledReason?: string;
  readonly onDownload: (kind: StudioArtifactKind) => void;
}

export function ArtifactMenu({ currentRun, disabledReason, downloading, onDownload, readyRun }: ArtifactMenuProps) {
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

  const run = readyRun ?? currentRun;
  const fresh = readyRun !== undefined;
  return (
    <div ref={root} className="artifact-menu">
      <button
        ref={trigger}
        className="button button-quiet button-editor"
        type="button"
        aria-expanded={open}
        aria-controls="artifact-panel"
        onClick={() => setOpen((value) => !value)}
      >
        <PackageOpen aria-hidden="true" /> Export
      </button>
      {open ? (
        <section id="artifact-panel" className="artifact-panel" aria-label="Run artifacts">
          <div className="artifact-panel-head">
            <div>
              <strong>Export this revision</strong>
              <span>{run ? `Source ${run.sourceRevision.slice(0, 12)}` : "Compile the current draft first"}</span>
            </div>
            <button
              ref={close}
              className="icon-button"
              type="button"
              aria-label="Close export menu"
              onClick={() => dismiss()}
            >
              <X aria-hidden="true" />
            </button>
          </div>
          {!fresh ? (
            <p className="artifact-stale" role="status">
              {disabledReason ??
                (run
                  ? "Artifacts are stale. Wait for the current revision to verify before downloading."
                  : "No compiled artifacts yet.")}
            </p>
          ) : null}
          <div className="artifact-list">
            {run?.artifacts.map((descriptor) => (
              <button
                key={descriptor.kind}
                className="artifact-row"
                type="button"
                disabled={!fresh || downloading !== undefined}
                onClick={() => onDownload(descriptor.kind)}
              >
                <span className="artifact-row-icon">
                  <Download aria-hidden="true" />
                </span>
                <span>
                  <strong>{artifactLabels[descriptor.kind]}</strong>
                  <small>{formatArtifactBytes(descriptor.bytes)}</small>
                </span>
                <code>{descriptor.kind}</code>
              </button>
            )) ?? <p className="artifact-empty">The six fixed run artifacts will appear here.</p>}
          </div>
          <p className="artifact-local-note">
            Drafts remain in this browser. Compile runs stay in the local temporary service and expire.
          </p>
        </section>
      ) : null}
    </div>
  );
}
