import type { StudioCompileSuccess } from "pptx-ui/studio-protocol";
import type { StudioCompileState } from "./state";
import { guidanceForDiagnostic } from "./diagnostic-guidance";

export interface ProofPanelProps {
  readonly compile: StudioCompileState;
  readonly run?: StudioCompileSuccess;
  readonly canExport: boolean;
  readonly exporting: boolean;
  readonly onExport: () => void;
  readonly onSelectDiagnostic: (nodeId: string) => void;
}

export default function ProofPanel({
  canExport,
  compile,
  exporting,
  onExport,
  onSelectDiagnostic,
  run,
}: ProofPanelProps) {
  if (!run)
    return (
      <section className="editor-proof" aria-label="Compiler proof">
        <div className="proof-head">
          <div>
            <h4>No proof without a run.</h4>
            <p>
              {compile.status === "unavailable"
                ? compile.message
                : "Compile the current presentation to inspect its exports and diagnostics."}
            </p>
          </div>
          <span className="proof-badge proof-badge-muted">
            <i />
            Not compiled
          </span>
        </div>
      </section>
    );
  const errors = run.diagnostics.filter((diagnostic) => diagnostic.severity === "error");
  return (
    <section className="editor-proof" aria-label="Compiler proof">
      <div className="proof-head">
        <div>
          <h4>Proof from the compiler.</h4>
          <p>
            Run {run.runId} · source {run.sourceRevision.slice(0, 12)} · compiled {run.compiledRevision.slice(0, 12)}
          </p>
        </div>
        <span className={`proof-badge ${errors.length > 0 ? "proof-badge-error" : ""}`}>
          <i />
          {errors.length > 0 ? `${errors.length} blocking` : "Export ready"}
        </span>
      </div>
      <div className="proof-list proof-stats">
        <article className="proof-check">
          <span>{run.stats.slideCount}</span>
          <b>Slides</b>
          <small>Semantic slides compiled</small>
        </article>
        <article className="proof-check">
          <span>{run.stats.nodeCount}</span>
          <b>Nodes</b>
          <small>Native semantic objects</small>
        </article>
        <article className="proof-check">
          <span>{run.stats.textNodeCount}</span>
          <b>Text nodes</b>
          <small>Editable text objects</small>
        </article>
        <article className="proof-check">
          <span className={run.stats.overflowCount > 0 ? "proof-stat-error" : ""}>{run.stats.overflowCount}</span>
          <b>Overflows</b>
          <small>Reported by the real layout pass</small>
        </article>
      </div>
      {run.diagnostics.length > 0 ? (
        <div className="diagnostic-list" aria-label="Compiler diagnostics">
          {run.diagnostics.map((diagnostic, index) => {
            const guidance = guidanceForDiagnostic(diagnostic);
            return (
              <button
                key={`${diagnostic.code}-${diagnostic.nodeId ?? index}`}
                type="button"
                className={`diagnostic diagnostic-${diagnostic.severity}`}
                onClick={() => {
                  if (diagnostic.nodeId) onSelectDiagnostic(diagnostic.nodeId);
                }}
                disabled={!diagnostic.nodeId}
                aria-label={`${diagnostic.severity}: ${diagnostic.code}. ${guidance.whatHappened}${diagnostic.nodeId ? " Select its semantic field." : ""}`}
              >
                <strong>{diagnostic.code}</strong>
                <span>{diagnostic.message}</span>
                <span className="diagnostic-guidance">
                  <b>What happened</b>
                  {guidance.whatHappened}
                  <b>How to fix</b>
                  {guidance.howToFix}
                </span>
                {diagnostic.nodeId ? <code>{diagnostic.nodeId}</code> : null}
              </button>
            );
          })}
        </div>
      ) : (
        <p className="proof-clean">No diagnostics for this source revision and target.</p>
      )}
      <div className="proof-foot">
        <span>
          {run.artifacts.length} fixed artifacts · {run.target}
        </span>
        <button type="button" className="proof-export" onClick={onExport} disabled={!canExport || exporting}>
          {exporting ? "Preparing download…" : canExport ? "Download native .pptx" : "Resolve blocking diagnostics"}
        </button>
      </div>
    </section>
  );
}
