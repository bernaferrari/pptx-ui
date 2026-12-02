import type { StudioTarget } from "./studio-protocol.js";

export const STUDIO_METRIC_SCHEMA_VERSION = 1 as const;

export type StudioMetricName = "first-patch" | "compile" | "pptx-export" | "source-reopen";
export type StudioMetricStage = "edit" | "compile" | "export" | "reopen";
export type StudioMetricOutcome = "success" | "failure" | "cancelled";

export interface StudioMetricEvent {
  readonly schemaVersion: typeof STUDIO_METRIC_SCHEMA_VERSION;
  readonly name: StudioMetricName;
  readonly productVersion: string;
  readonly stage: StudioMetricStage;
  readonly outcome: StudioMetricOutcome;
  readonly target?: StudioTarget;
  readonly patternId?: string;
  readonly durationMs?: number;
  readonly diagnosticCodeCounts?: Readonly<Record<string, number>>;
}

export interface StudioMetricsSink {
  /** Metrics remain off unless a caller explicitly supplies an enabled sink. */
  readonly enabled: boolean;
  write(event: StudioMetricEvent): void | Promise<void>;
}

const eventKeys = new Set([
  "schemaVersion",
  "name",
  "productVersion",
  "stage",
  "outcome",
  "target",
  "patternId",
  "durationMs",
  "diagnosticCodeCounts",
]);
const names = new Set<StudioMetricName>(["first-patch", "compile", "pptx-export", "source-reopen"]);
const stages = new Set<StudioMetricStage>(["edit", "compile", "export", "reopen"]);
const outcomes = new Set<StudioMetricOutcome>(["success", "failure", "cancelled"]);
const targets = new Set<StudioTarget>(["wide", "standard", "portrait"]);
const safeLabel = /^[A-Za-z0-9][A-Za-z0-9._/-]{0,127}$/u;

function isRecord(value: unknown): value is Readonly<Record<string, unknown>> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/**
 * Runtime gate for metrics adapters. It deliberately rejects arbitrary keys,
 * nested payloads, identifiers, paths, URLs, source locations, and errors.
 */
export function isStudioMetricEvent(value: unknown): value is StudioMetricEvent {
  if (!isRecord(value) || Object.keys(value).some((key) => !eventKeys.has(key))) return false;
  if (value.schemaVersion !== STUDIO_METRIC_SCHEMA_VERSION) return false;
  if (typeof value.name !== "string" || !names.has(value.name as StudioMetricName)) return false;
  if (typeof value.productVersion !== "string" || !safeLabel.test(value.productVersion)) return false;
  if (typeof value.stage !== "string" || !stages.has(value.stage as StudioMetricStage)) return false;
  if (typeof value.outcome !== "string" || !outcomes.has(value.outcome as StudioMetricOutcome)) return false;
  if (value.target !== undefined && (typeof value.target !== "string" || !targets.has(value.target as StudioTarget)))
    return false;
  if (value.patternId !== undefined && (typeof value.patternId !== "string" || !safeLabel.test(value.patternId)))
    return false;
  if (
    value.durationMs !== undefined &&
    (typeof value.durationMs !== "number" || !Number.isFinite(value.durationMs) || value.durationMs < 0)
  )
    return false;
  if (value.diagnosticCodeCounts !== undefined) {
    if (!isRecord(value.diagnosticCodeCounts)) return false;
    for (const [code, count] of Object.entries(value.diagnosticCodeCounts)) {
      if (!safeLabel.test(code) || typeof count !== "number" || !Number.isSafeInteger(count) || count < 0) return false;
    }
  }
  return true;
}

export const disabledStudioMetricsSink: StudioMetricsSink = Object.freeze({
  enabled: false,
  write() {},
});

export function createStudioMetricsRecorder(
  sink: StudioMetricsSink = disabledStudioMetricsSink,
): (event: StudioMetricEvent) => Promise<void> {
  return async (event) => {
    if (!isStudioMetricEvent(event))
      throw new Error("Studio metric event contains a non-allowlisted or invalid field.");
    if (!sink.enabled) return;
    await sink.write(
      Object.freeze({
        ...event,
        ...(event.diagnosticCodeCounts === undefined
          ? {}
          : { diagnosticCodeCounts: Object.freeze({ ...event.diagnosticCodeCounts }) }),
      }),
    );
  };
}

/** Explicit local-only sink for tests and opt-in debugging. */
export function createMemoryStudioMetricsSink(): StudioMetricsSink & { readonly events: readonly StudioMetricEvent[] } {
  const events: StudioMetricEvent[] = [];
  return {
    enabled: true,
    events,
    write(event) {
      events.push(event);
    },
  };
}
