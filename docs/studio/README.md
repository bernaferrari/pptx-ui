# Studio (experimental, scope frozen)

Studio is the local visual editing loop in `website/`. It is **experimental**,
and its scope is **frozen** until the compiler reaches the trusted beta
described in [ROADMAP § 0.1](../ROADMAP.md#01--trusted-compiler-beta). See
[ADR 0021](../decisions/0021-freeze-studio-scope.md) for the reasoning.

While the freeze holds:

- Studio receives bug fixes, security fixes and changes the compiler forces on it.
- No new editing verbs. The closed list in `AGENTS.md` invariant 9 and
  [ADR 0009](../decisions/0009-semantic-direct-manipulation.md) stays as it is.
- No new Studio-only documents. Update the pages below instead.
- Compiler work comes first: fonts, line-break fidelity, accessibility, content
  budgets and the release pipeline.

The kill switch, withdrawal rules and owner are unchanged (`AGENTS.md` invariant 9).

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
