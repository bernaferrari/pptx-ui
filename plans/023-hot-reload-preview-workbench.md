# Plan 023 — Upgrade `pptx-ui preview` into a hot-reload demo-grade workbench

**Status:** DONE (2026-08-25)
**Written against commit:** `5560d5b` (2026-08-24)
**Category:** Direction / DX — the "fall in love" moment
**Effort:** M · **Risk of fix:** Low–Medium · **Confidence:** High

## Why this matters

The React Email hook is not the renderer; it is _save file → see email_ in under
a second. This repo already has that skeleton and it is good: `pptx-ui preview`
(packages/cli/src/index.ts, `startDevServer`, line ~386) watches the deck module
with `node:fs.watch` (line 1 imports it), transpiles TSX in-process via the
bundled `typescript` package, rebuilds, and pushes SSE events on `/events`;
an injected inline client (lines ~330–362) reloads the page on `built` and shows
a styled error overlay on `build-error`. It serves `/deck.pptx`,
`/manifest.json`, `/diagnostics.json`, `/layout.json` alongside `/`.

What is missing is presentation: the preview is a bare HTML page with no slide
navigation, no PPTX download affordance, no diagnostics surface. A newcomer's
first run looks like a plain document instead of a live compiler workbench.

This plan upgrades the existing server in place. It does NOT introduce Vite,
HMR protocols, or a second dev stack — the existing SSE + reload loop is
sufficient because every save produces a full recompile anyway.

## Current state (verified at HEAD)

- `startDevServer(options)` in packages/cli/src/index.ts:
  - output goes to a `mkdtemp("pptx-ui-preview-")` dir; state holds
    `{ html?, result?, error?, generation }`.
  - routes: `/` (preview HTML), `/events` (SSE), `/deck.pptx`,
    `/manifest.json`, `/diagnostics.json`, `/layout.json`.
  - injected client script listens for `built` → `location.reload()`,
    `build-error` → overlay with message text.
- `injectPreviewClient(html)` is the only UI customization point today.
- The website Studio (website/src/editor.tsx) is a separate, richer client aimed
  at DeckSpec editing — out of scope here; this plan is about the per-project
  CLI loop (`pptx-ui preview examples/hello/deck.tsx`) advertised in README.
- Example deck: examples/hello/deck.tsx renders one slide with one title Text.

## Constraints

- Repo invariants: HTML preview shares resolved point geometry but is never a
  pixel-WYSIWYG claim (AGENTS.md invariant 10, docs/ARCHITECTURE.md); keep that
  framing in any copy shown in the UI.
- No new dependencies. SSE + `fs.watch` + inline `<script>` only.
- All changes stay inside `packages/cli/src/index.ts` (+ its test) unless a step
  says otherwise.
- Keep `DevServerHandle`'s public shape backward compatible (`url`, `rebuild()`,
  `close()` are used by tests and possibly scripts).

## Steps

1. **Multi-slide navigation.** After compile, read slide count from
   `result.compile` layout/deck data (the compile result already carries the
   normalized deck; find slides where the renderer emits them). Emit preview
   HTML containing one `<section>` per slide plus a fixed-position pager
   (prev/next buttons + "n / m" label + keyboard ←/→ handlers) that toggles
   which section is visible. No framework — static HTML + ~40 lines of inline JS.

2. **Artifact bar.** Add a slim fixed top bar to the preview page:
   - links: `deck.pptx` (with `download` attribute), `manifest.json`,
     `diagnostics.json`, `layout.json`;
   - a diagnostics pill: green "0 issues" or red count linking to
     `/diagnostics.json`; derive from `result.compile.diagnostics`.
   - a footer note: "HTML preview shares compiled geometry with PPTX; PowerPoint
     rendering may differ (see conformance matrix)." — one sentence, honest.

3. **Error overlay hardening.** Extend the existing overlay to render structured
   diagnostics when present (message + `file:line` from the diagnostic's source
   location, plan 017 already attaches portable locations). Fall back to raw
   message text as today.

4. **Rebuild latency surfacing.** Log rebuild duration server-side and include
   `ms` in the SSE `built` event; show "rebuilt in 84 ms" briefly in the artifact
   bar. Compiles are ~10–150 ms for small decks; showing this number is the
   demo moment.

5. **Watch robustness.** Current watcher covers the single deck module. Also
   watch `assetRoot` for image asset changes referenced by the deck (cheap:
   reuse the same FSWatcher pattern; debounce rebuilds by 50 ms so editors'
   multi-write saves trigger one rebuild).

## Verification

- Existing tests: tests/renderers-and-cli.test.mjs and
  tests/author-source-preview.test.mjs cover `startDevServer`. Run
  `npm test -- tests/renderers-and-cli.test.mjs tests/author-source-preview.test.mjs`
  (adjust to repo's runner invocation style).
- Add tests following those files' patterns:
  - preview HTML contains N slide sections and the pager markup for a 2+ slide deck;
  - `/events` still emits `built` after a forced `rebuild()`;
  - build-error path still yields overlay payload; structured diagnostic fields
    appear when the compile result carries source locations;
  - artifact bar links exist for all four artifact routes.
- Manual smoke: `pptx-ui preview examples/hello/deck.tsx`, edit the title text,
  confirm reload < 300 ms and pill shows "0 issues"; then introduce a deliberate
  type error and confirm the overlay names file:line.

## Out of scope

- Any editing surface (Studio owns semantic edits; AGENTS.md invariant 9).
- Multi-file TSX graphs (server documents the limitation; ROADMAP §0.1 owns
  bundler integration).
- Pixel-perfect PowerPoint preview (explicitly forbidden).

## Done criteria

- [ ] `pnpm verify` green including new tests.
- [ ] Manual smoke above passes; rebuild-to-reload under 500 ms on hello example.
- [ ] `DevServerHandle` public API unchanged; existing tests unmodified except
      where assertions legitimately strengthened.

## Maintenance notes

- When incremental subtree compilation lands (ROADMAP §0.1), the SSE `built`
  event can carry a changed-slide set; the pager is built so per-slide refresh
  slots in without protocol change.
