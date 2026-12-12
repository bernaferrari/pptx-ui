# Studio (experimental, scope frozen)

Studio is the local visual editing loop in `website/`. It is **experimental**,
and its scope is **frozen** until the compiler reaches the trusted beta
described in [ROADMAP § 0.1](../ROADMAP.md#01--trusted-compiler-beta). See
[ADR 0021](../decisions/0021-freeze-studio-scope.md) for the reasoning.

While the freeze holds:

- Studio receives bug fixes, security fixes and changes the compiler forces on it.
- No new editing verbs. The closed list in the [Studio contract](#studio-contract) and
  [ADR 0009](../decisions/0009-semantic-direct-manipulation.md) stays as it is.
- No new Studio-only documents. Update the pages below instead.
- Compiler work comes first: fonts, line-break fidelity, accessibility, content
  budgets and the release pipeline.

The kill switch, withdrawal rules and owner are unchanged; see the [Studio contract](#studio-contract).

## Studio contract

`AGENTS.md` invariant 9 points here. These rules bind any change to Studio.

- Pixel WYSIWYG is out of scope: the preview iframe, browser layout and freeform
  x/y are never treated as the document.
- Studio offers a closed verb set: `select`, `set-text`, `reorder`, `set-gap`,
  `set-padding`, `return-to-flow` and `place` (already-placed hosts only). Each
  verb emits a revision-checked `DeckPatch` against an explicit id, is gated by
  `survivesCompose`, and declares a write-back class.
- A new verb requires an ADR 0009 addendum.
- Kill switch: `localStorage["pptx-ui.studio.semanticCanvas"] === "0"` (on by
  default). With the flag off, Studio is inspector-only editing plus a view-only
  outline (Alternative A). That does not bring back implicit drag-to-place.
- Promotion past the experimental boundary stays gated by
  [ROADMAP § 1.x](../ROADMAP.md).
- Withdrawal: Studio is withdrawn when `pnpm verify` is red on compiler
  packages, when `tests/lint-and-patch.test.mjs` or
  `tests/schema-contracts.test.mjs` fail, or when the compatibility/viewer suite
  fails.
- Owner: Studio maintainers (`website` and the Studio modules in `pptx-ui`).

## Pages

| Page                                                            | What it covers                                              |
| --------------------------------------------------------------- | ----------------------------------------------------------- |
| [Quickstart](STUDIO_QUICKSTART.md)                              | Start Studio and make a first edit                          |
| [Capabilities](STUDIO_CAPABILITIES.md)                          | What Studio can and cannot edit, with evidence              |
| [Semantic direct manipulation](SEMANTIC_DIRECT_MANIPULATION.md) | The closed verb set and how each edit becomes a `DeckPatch` |
| [Source write-back](SOURCE_WRITEBACK.md)                        | How edits reach TSX source, and when they are refused       |
| [Security](STUDIO_SECURITY.md)                                  | Local server trust boundaries                               |
| [Performance](STUDIO_PERFORMANCE.md)                            | Scheduling, workers and budgets                             |
| [Accessibility](STUDIO_ACCESSIBILITY.md)                        | Keyboard and screen-reader support in the editor            |
| [Metrics](STUDIO_METRICS.md)                                    | What Studio measures locally                                |
| [Troubleshooting](STUDIO_TROUBLESHOOTING.md)                    | Common failures and fixes                                   |
| [Releasing](RELEASING_STUDIO.md)                                | The alpha release checklist                                 |
