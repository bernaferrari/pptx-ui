# ADR 0021: Freeze Studio scope until the compiler beta

- Status: accepted
- Date: 2026-12-09

## Context

Before any public package release, the repository carried a compiler, an MCP
agent loop, TSX source write-back, a foreign-template bridge, click-to-reveal
steps, a source registry and an experimental visual editor (Studio). Studio
alone had ten top-level documents. Each surface has to keep working through
compiler changes, and the compiler's own trust gaps (font fidelity, line-break
drift in real viewers, accessibility metadata, content-budget recovery) are
what decide whether a generated deck is usable.

ROADMAP already places visual authoring last ("only after compiler trust").
The code did not reflect that ordering: Studio kept gaining features while
compiler beta items stayed open.

## Decision

1. Studio stays experimental and its scope is frozen until the ROADMAP 0.1
   trusted compiler beta ships. It gets bug fixes, security fixes and changes
   the compiler requires, but no new verbs, panels or documents.
2. Studio documents move to `docs/studio/` behind a single index page, so the
   top level of `docs/` describes the compiler.
3. The closed verb set, kill switch, withdrawal rules and ownership in
   `AGENTS.md` invariant 9 are unchanged. Adding a verb still requires an ADR
   0009 addendum, and an addendum is out of scope while this freeze holds.

## Consequences

- Compiler work (fonts, line-break drift, visual regression, accessibility,
  budget fallbacks, multilingual text) gets priority without competing Studio work.
- Links to the old `docs/STUDIO_*.md`, `docs/SOURCE_WRITEBACK.md`,
  `docs/SEMANTIC_DIRECT_MANIPULATION.md` and `docs/RELEASING_STUDIO.md` paths
  now point into `docs/studio/`. Historical plans in `plans/` keep their
  original paths because they record past state.
- Lifting the freeze requires a new ADR that cites the shipped 0.1 release.
