# ADR 0032: `pptx-ui build` stops on errors

- Status: accepted
- Date: 2026-12-10

## Context

`pptx-ui build` wrote a `.pptx` and exited 0 when the deck had ERROR
diagnostics, such as overflowing text or a missing image. Only `--strict` made
errors fatal. Scripts and CI treated a broken deck as a good build, which goes
against invariant 6: never silently drop an unsupported feature.

## Decision

- With any ERROR diagnostic, `build` exits 1 and writes no `.pptx` or
  manifest. It removes a stale one left by an earlier run.
- It still writes the HTML preview, the diagnostics JSON and the layout
  snapshot, so the failure can be inspected.
- `--allow-errors` (and `allowErrors` on `buildDeck`) writes the deck anyway.
- `buildDeck` throws `DeckBuildError`, which carries the compile result and the
  paths it wrote.
- `--strict` is still accepted, does nothing, and is no longer documented.

## Consequences

Builds that passed with errors now fail. To keep the old behavior, add
`--allow-errors`. Warnings never fail a build.
