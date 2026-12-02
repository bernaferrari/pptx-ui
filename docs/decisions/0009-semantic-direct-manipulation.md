# ADR 0009: Semantic direct manipulation

- Status: accepted
- Date: 2026-08-22
- Owner: Studio maintainers (`website` + `@pptx-ui/components`)

## Context

Studio already ships a visual overlay on compiler HTML: select, type, reorder,
and measure. A later freeform pass offered implicit `position: absolute` as if
the iframe were a second layout engine. That split the product identity —
DeckSpec remains the document, but the canvas looked like junior Keynote.

Pixel WYSIWYG (treating the preview iframe, browser layout, or freeform x/y as
a document) stays out of scope. Experimental Studio still needs a closed,
compose-honest verb list so the 80% loop can feel like a slide without opening
an unbounded editor.

## Decision

1. The canvas is a manipulation layer on compiler HTML. Every offered gesture
   is a semantic verb that emits a revision-checked `DeckPatch` against an
   explicit id, gated by `survivesCompose`, with a declared write-back class.
2. The v1 closed verb set is: `select`, `set-text`, `reorder`, `set-gap`,
   `set-padding`, `return-to-flow`, `place` (already-placed hosts only).
3. New verbs require an addendum to this ADR. There is no open “any surviving
   DeckPatch” clause.
4. A node is placed iff `style.position === "absolute"`. Otherwise it is in
   flow. Metric Grid stays flow-first. Implicit off-axis drag-to-place is
   frozen. Leave-grid is not a v1 verb.
5. Return to flow is lossless only through Studio `PlacementMemory`. No
   snapshot means the action is disabled. Memory lives in IndexedDB database
   `pptx-ui-studio` at `STUDIO_IDB_VERSION = 2`, store `placement-memory`.
   `STUDIO_DRAFT_STORAGE_VERSION` stays 1.
6. The kill switch is `localStorage["pptx-ui.studio.semanticCanvas"] === "0"`
   (default on). Flag-off is Alternative A: inspector-only editing plus a
   view-only outline. It does not restore implicit drag-to-place.
7. Preview stays `sandbox="allow-same-origin"` without `allow-scripts`.
   `committedSrcDoc` is React state bound to `<iframe srcDoc>`.
8. Promotion of Studio past the experimental boundary remains gated by
   [ROADMAP.md](../ROADMAP.md) § 1.x.

## Withdrawal gate

If any gate is red, set the flag to `"0"` or revert the overlay-verb work.

| Gate            | Command / suite                                                                   | Owner                                                  |
| --------------- | --------------------------------------------------------------------------------- | ------------------------------------------------------ |
| Compiler        | `pnpm verify` red on `@pptx-ui/core`, `@pptx-ui/layout`, `@pptx-ui/render-pptx`   | Compiler maintainers                                   |
| Patch protocol  | `tests/lint-and-patch.test.mjs`, `tests/schema-contracts.test.mjs`                | `@pptx-ui/core`                                        |
| Compatibility   | viewer/compat suite (`tests/viewer-matrix.test.mjs` and documented compat checks) | Compat owners                                          |
| Studio contract | `website/src/editor.test.tsx`, `website/e2e/studio.spec.ts`                       | Studio maintainers (`website` + `@pptx-ui/components`) |

## Consequences

- Authors get Keynote _feel_ for type, reorder, and measure without making HTML
  or freeform x/y the source of truth.
- Already-placed drafts remain movable. They do not gain Return to flow unless
  this Studio session recorded a snapshot.
- Geometry and return-to-flow write-back stay `generated-tsx`.
- No DeckSpec / `DeckPatch` schema bump in this ADR.
