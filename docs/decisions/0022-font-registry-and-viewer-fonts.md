# ADR 0022: Deck font registry and viewer font names

- Status: accepted
- Date: 2026-12-09

## Context

Missing-font detection relied on a hard-coded list of 13 families, and every
theme defaulted to "Liberation Sans". That name was written verbatim into PPTX
files, although PowerPoint and Google Slides do not ship it. Every default deck
therefore opened with a substituted font. Authors had no way to declare a
brand font's files, an intended fallback, or where the font is installed.

## Decision

1. `<Deck fonts>` accepts `FontRegistration` entries: `family`, optional
   `files` (registered with the measurer before layout), optional `fallback`
   (the family to measure with when the font is not installed) and optional
   `availableIn` (viewers known to have it).
2. `compile()` wraps the measurer with `withFontRegistry`. Font files are
   loaded through the optional `TextMeasurer.registerFonts` method, which the
   Skia measurer implements. File paths never enter layout IR, snapshots or
   manifests; `LayoutDeck.fonts` carries only family, fallback, availability
   and `hasFiles`.
3. Layout keeps measuring open metric-compatible families (Liberation, Arimo,
   Tinos, Cousine, Carlito, Caladea). PPTX export writes the viewer family
   they match (`exportFontFamily`), so the file names Arial rather than
   Liberation Sans. Line breaks are unchanged because the metrics are identical.
4. Lint adds `font/unavailable-in-viewer` (warning, once per family) using a
   curated per-viewer table and the deck's compatibility profile. A declared
   fallback downgrades `font/missing` to `font/fallback` (info). A
   metric-identical substitution is no longer reported.

## Consequences

- The viewer table is conservative and not exhaustive. `availableIn` overrides it.
- Text fidelity in real viewers is measured separately by line-break drift
  (`measureLineBreakDrift`, `scripts/line-break-drift.ts`) from any viewer PDF.
  The viewer-matrix workflow writes a drift report next to each verified export.
