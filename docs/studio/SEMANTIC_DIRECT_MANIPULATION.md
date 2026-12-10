# Semantic direct manipulation

| Field    | Value                                                         |
| -------- | ------------------------------------------------------------- |
| Status   | Implemented experimental contract                             |
| Decision | [ADR 0009](../decisions/0009-semantic-direct-manipulation.md) |
| Owner    | Studio maintainers (`website` + `@pptx-ui/components`)        |

PPTX UI composes a semantic deck and lets an author manipulate it like a slide.
The semantic `DeckSpec` remains the document; compiled HTML and PPTX remain
render targets. The canvas is an interaction layer over inert compiler HTML, not
a browser-layout authoring model.

## Product boundary

- Every committed gesture targets a stable explicit semantic ID.
- Every mutation is a revision-checked `DeckPatch` with an inverse.
- A gesture is offered only when `survivesCompose` says its meaning will survive
  target composition.
- Every committable verb has a declared write-back class.
- Geometry uses canonical points. The iframe is never sampled as source data.
- New verbs require an ADR 0009 addendum.

This gives Studio Keynote-like directness for selection, text, reorder, and
spacing while preserving the React Email-like compiler boundary.

## Closed verb set

| Verb             | Current meaning                                                                | Commit path                        |
| ---------------- | ------------------------------------------------------------------------------ | ---------------------------------- |
| `select`         | Select a semantic host by `data-node-id`                                       | No patch                           |
| `set-text`       | Commit text from inline editing or the inspector                               | `set-text`                         |
| `reorder`        | Move an in-flow Metric Grid item among canonical siblings                      | `remove-node` + `insert-child`     |
| `set-gap`        | Change a compose-surviving gap                                                 | `set-props`                        |
| `set-padding`    | Change compose-surviving padding                                               | `set-props`                        |
| `place`          | Move or resize a host already authored as `position: "absolute"`               | `set-props`                        |
| `return-to-flow` | Restore the exact style captured before the first place in this Studio session | `set-props` from `PlacementMemory` |

The canvas does not turn an in-flow card, header, or text leaf into an absolute
object through an off-axis drag. A selected text leaf that is not in text-edit
mode does not reinterpret arrow keys as card reorder or pixel movement.

## Flow and placed nodes

A node is **placed** when its semantic style has
`position: "absolute"`. Every other node is **in flow**.

In-flow Metric Grid cards can be reordered along their layout axis. Supported
gaps and padding can be measured and changed. New placement, resize handles, and
pixel nudges are refused.

Placed hosts can be moved and resized when the write survives target
composition. Placement does not imply `allowOutside`; out-of-slide geometry
remains diagnosable. Target-only pattern wrappers and slide roots are never
placeable hosts.

## Lossless return to flow

Studio records the complete pre-place style on the first placement in
`PlacementMemory`. Subsequent moves retain that original snapshot. Return to
flow replaces the full style with the snapshot, then clears it. When no snapshot
exists, the action is disabled; Studio does not guess which geometry keys to
remove.

Placement memory is Studio-only state in IndexedDB database `pptx-ui-studio`,
database version 2, object store `placement-memory`. It is keyed by draft ID and
is removed with the matching draft during deletion or eviction. DeckSpec and
`STUDIO_DRAFT_STORAGE_VERSION` remain version 1.

## Preview and target composition

The iframe displays the compiler's HTML artifact with
`sandbox="allow-same-origin"`, no scripts, and no referrer. Same-origin access is
used only to map `data-node-id`, install the closed overlay, and read compiled
rectangles for interaction feedback.

`PreviewFrame` keeps the last good HTML in `committedSrcDoc` state while an
inline text edit is active. Enter or blur commits; Escape cancels. A maximum
1.5-second hold cancels an abandoned active edit before swapping the new
artifact. After iframe load, the overlay reconnects by semantic ID. The release
budget for that reconnect is under 50 ms.

Target changes recompose from the canonical source document. They never derive
one target from another or scale a finished slide. Studio announces the target
transition and checks the compiled layout artifact for placed nodes outside the
new slide. The author may keep the placement or return to flow when a snapshot
exists.

## Source write-back

Write-back is a separate capability from a successful semantic patch:

- direct primitive literals use the hash-checked source-map path;
- registered Metric Grid content/reorder operations use the pattern adapter;
- style and absolute geometry use generated TSX;
- expressions, ambiguous ownership, stale hashes, and unsupported component
  internals are refused.

Source-map paths are project-relative, revision-bound, and keyed by explicit
semantic ID. See [ADR 0007](../decisions/0007-compiler-backed-studio.md) and
[Source write-back](SOURCE_WRITEBACK.md).

## Feature flag and withdrawal

The experimental canvas is on by default. Setting
`localStorage["pptx-ui.studio.semanticCanvas"]` to `"0"` leaves inspector
editing and a view-only outline. It does not restore implicit freeform behavior.

Use the ADR 0009 withdrawal gate when compiler, patch-protocol,
compatibility/viewer, or Studio interaction tests are red. Promotion beyond the
experimental boundary remains gated by
[the roadmap](../ROADMAP.md#1x--visual-authoring-only-after-compiler-trust).

## Executable evidence

- `website/src/studio/canvas-overlay.test.ts` — routing, placed/flow predicates,
  measurement, editing, and overlay behavior.
- `website/src/editor.test.tsx` — preview hold/reconnect, target transitions,
  refusal behavior, and return-to-flow UI.
- `website/src/studio/drafts.test.ts` — IndexedDB v1-to-v2 upgrade and placement
  memory lifecycle.
- `tests/lint-and-patch.test.mjs` and `tests/schema-contracts.test.mjs` — patch
  and schema contracts.
- `tests/tsx-writeback.test.mjs` and
  `tests/studio-source-writeback.test.mjs` — source-map and pattern-adapter
  boundaries.
- `website/e2e/studio.spec.ts` — real-browser semantic canvas behavior.

## Related architecture

- [Architecture](../ARCHITECTURE.md)
- [Studio capability matrix](STUDIO_CAPABILITIES.md)
- [Studio security](STUDIO_SECURITY.md)
- [Studio performance](STUDIO_PERFORMANCE.md)
- [ADR 0001: Semantic IR, not HTML](../decisions/0001-semantic-ir-not-html.md)
- [ADR 0007: Compiler-backed Studio](../decisions/0007-compiler-backed-studio.md)
- [ADR 0009: Semantic direct manipulation](../decisions/0009-semantic-direct-manipulation.md)
