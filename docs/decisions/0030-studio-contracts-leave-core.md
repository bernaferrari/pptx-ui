# ADR 0030: Studio contracts leave core; slimmer public entries

- Status: accepted
- Date: 2026-12-10

## Context

`@pptx-ui/core` promises zero runtime dependencies and nothing beyond the
semantic IR, normalization, lint and patches. It also shipped `./studio`: the
Studio request and response protocol, target metrics and the foreign-template
spec. Only the experimental Studio app, the CLI's Studio server and the template
bridge used them, yet every deck author installed and versioned them.

`pptx-ui/components`, the stable component barrel, mixed reusable slide
components with Studio machinery: target composition, the Studio starter deck
and the MetricGrid source-edit adapter. The package root also exported
`renderReactTree` and `semanticToReactNode`, which are React-adapter internals
that `@pptx-ui/react` already owns.

## Decision

- The Studio contracts move to `pptx-ui/studio-protocol`, tier `internal`. That
  entry is browser-safe and holds the protocol, metrics, template spec, target
  composition, the starter deck and the source-edit adapter. `pptx-ui/studio`
  stays the Node-side Studio runtime.
- `@pptx-ui/core/studio` and `pptx-ui/components/studio-starter` are removed.
- Pattern identity (`metricGridPattern`, `patternRole`,
  `PresentationPatternMetadata`) moves to `components/pattern-metadata.ts`. Slide
  patterns stamp it on their root, so it stays in `pptx-ui/components`, and the
  registry copies that small file instead of all of target composition.
- The `pptx-ui` root no longer re-exports `renderReactTree` or
  `semanticToReactNode`. Import them from `@pptx-ui/react`.
- React wrappers for slide patterns accept `ReactNode` in their slots
  (`TwoColumnSlide` columns, list item `content`), so JSX type-checks there.

## Consequences

- Core is back to the IR and its tooling. Studio work no longer touches core's
  API report.
- Studio, the CLI server and the MCP tools import `pptx-ui/studio-protocol`.
  That is an internal subpath with no compatibility promise.
- Registry items that copied `target-composition.ts` now copy
  `pattern-metadata.ts`, which has no Studio dependency.
