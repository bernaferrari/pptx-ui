/** Slide canvases a pattern declares it can lay out for. */
export type PatternTarget = "wide" | "standard" | "portrait";

/** Identity a pattern stamps on its root so tools can recognise it after compilation. */
export interface PresentationPatternMetadata {
  readonly id: string;
  readonly version: number;
  readonly supportedTargets: readonly PatternTarget[];
}

export const metricGridPattern: PresentationPatternMetadata = Object.freeze({
  id: "metric-grid",
  version: 1,
  supportedTargets: Object.freeze(["wide", "standard", "portrait"] satisfies PatternTarget[]),
});

const patternRolePrefix = "pptx-ui.pattern/";

/** The `role` value a pattern root carries, such as `pptx-ui.pattern/metric-grid@1`. */
export function patternRole(metadata: Pick<PresentationPatternMetadata, "id" | "version">): string {
  return `${patternRolePrefix}${metadata.id}@${metadata.version}`;
}
