# Plan 024 — Showcase gallery: one deck that makes people want it

**Status:** DONE (2026-08-25)
**Written against commit:** `5560d5b` (2026-08-24)
**Category:** Direction / docs — the "fall in love" surface
**Effort:** M · **Risk of fix:** Low · **Confidence:** High

## Why this matters

The repo's pitch is "the React Email of decks" and its best proof would be the
React Email move: a gallery where every rendered slide is compiled from real,
readable TSX you can view in one click. Today the only examples are
`examples/hello/deck.tsx` (one slide, one text box) and
`examples/research-deck` (8 slides, built for local QA, source split across
`src/`, not gallery-shaped). Nothing on the website shows compiled output next
to the code that produced it.

The website (website/src/App.tsx) already has hero copy, a workflow section, a
registry section, and an embedded Studio. The gap is _evidence_: beautiful
slides + their source, side by side.

## Current state

- `examples/research-deck/`: full 8-slide deck with assets, `build.mjs`,
  own package.json; renders 268 nodes in ~151 ms with 1 converted asset.
  It proves breadth (tables? charts? patterns?) but is QA-flavored.
- `registry/`: `registry.json`, `schema.json`, `items/` — source-owned patterns
  installable via `pptx-ui add`. Gallery items can double as registry items so
  the gallery is never hand-maintained decoration.
- Website build: `pnpm website:build` (vite). No CI dependency on this plan
  beyond keeping typecheck green (`pnpm --dir website typecheck`).
- `scripts/render-example.mjs` exists for rendering example artifacts.

## Constraints

- AGENTS.md component-quality rules apply to every gallery deck: content
  budgets declared, semantic tokens over literal colors in reusable pieces,
  explicit stable IDs everywhere, no arbitrary CSS as layout contract.
- Every gallery deck must compile clean under `pnpm verify` gates: 0 errors,
  0 warnings, 0 overflows, no silent minFontSize violations.
- Slides shown on the website must be compiled HTML from the real compiler —
  never hand-written mockups of slides. (Invariant: semantic tree is source of
  truth; faking output in marketing pages would violate the repo's own honesty
  contract.)
- Tailwind usage must pass strict utility diagnostics if used; prefer plain
  semantic props in showcase sources to keep them copy-pasteable without the
  tailwind package.

## Steps

1. **Create `examples/gallery/` with 4–6 themed mini-decks**, each 2–4 slides,
   each demonstrating one family:
   - `title-deck.tsx` — title + section-divider patterns;
   - `metrics-deck.tsx` — KPI grid using the existing Metric Grid pattern from
     the registry/components;
   - `timeline-deck.tsx` — process/connector primitives;
   - `quote-deck.tsx` — pull-quote typography roles;
   - optionally reuse `research-deck/src` patterns for a dense content slide.
     Each exports `deck` following examples/hello/deck.tsx conventions
     (`/** @jsxImportSource @pptx-ui/jsx */`, named export).

2. **Build script** `examples/gallery/build.mjs` modeled on
   `examples/research-deck/build.mjs`: compiles each deck, writes HTML + PPTX +
   manifest into `examples/gallery/dist/`, fails nonzero on any diagnostic.
   Wire into root scripts as `"gallery"` and include it in `verify`'s example
   step OR keep verify unchanged and run it in CI as a separate step (prefer
   extending `scripts/render-example.mjs` usage in CI to avoid slowing the
   main gate).

3. **Website gallery section** in website/src/App.tsx between workflow and
   Studio sections:
   - For each gallery deck: compiled slide thumbnails (static HTML snapshots
     embedded at site build time via a small vite plugin or prebuild script
     that inlines the compiled HTML fragments), plus a "view source" toggle
     showing the deck.tsx verbatim (imported as raw string at build time), and
     a download link to the compiled `.pptx`.
   - Keep it static: no runtime compiler in the browser. Site stays a pure
     static build.

4. **Registry cross-link**: add each reusable pattern used by the gallery to
   `registry/items/` if not already present, so `pptx-ui add <pattern>`
   reproduces what the visitor just saw. Verify with `pptx-ui registry`.

## Verification

- `node examples/gallery/build.mjs` → all decks compile, 0 diagnostics.
- `pnpm --dir website typecheck && pnpm website:build` green.
- New test `tests/gallery.test.mjs` following tests/renderers-and-cli.test.mjs
  patterns: assert every gallery deck compiles with zero errors/warnings/
  overflows and produces non-empty pptx/html artifacts.
- Manual: open built website locally, confirm thumbnails render and source
  toggles show real TSX.

## Out of scope

- Interactive in-browser editing of gallery decks (Studio exists for that).
- Screenshots via LibreOffice/headless PowerPoint (ROADMAP §0.2 workers).
- Publishing the site anywhere — this plan only builds it.

## Done criteria

- [ ] All gallery decks compile with zero diagnostics under the standard gate.
- [ ] Website shows ≥4 compiled decks with source toggles and pptx downloads.
- [ ] Every visual pattern in the gallery is installable via `pptx-ui add`.
- [ ] `tests/gallery.test.mjs` green in `npm test`.

## Maintenance notes

- Gallery decks are presentation source: they get linted like product code
  (Tailwind diagnostics are build failures per AGENTS.md).
- When visual regression snapshots land (ROADMAP §0.1), gallery decks become
  their first fixtures — keep them visually ambitious.
