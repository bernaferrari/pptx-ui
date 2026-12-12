# ADR 0028: Per-target text margins and Tailwind v4 theme import

- Status: accepted
- Date: 2026-12-10

## Context

Two items stood between the `0.1` beta and its own roadmap.

**Text margins.** The theme's `textMetrics.horizontalSafety` and
`verticalSafety` widen measured text so it still fits when a viewer sets type
wider than the measurer. They were one global value. Viewers differ: Keynote
fits 141 of 145 gallery text nodes exactly at 1.035, while PowerPoint and
Google Slides are unmeasured. A deck aimed at one viewer had no way to reserve
more room for it without reserving it everywhere.

**Tailwind v4 themes.** Apps that keep design tokens in a Tailwind v4 `@theme`
block could bring colors, radii and two font families through the shadcn
importer, but not their type scale, weights, leading, tracking, spacing,
shadows or container sizes. ADR 0006 allowed an optional bridge as long as
every emitted declaration still passes the presentation-safe allowlist.

## Decision

- `textMetrics.targets` maps a compatibility profile to replacement
  `horizontalSafety` / `verticalSafety` values. Normalization applies the
  entry for the deck's profile to the deck theme and each slide theme, then
  drops the table. Layout engines, measurers and renderers are unchanged and
  keep reading `textMetrics`; the layout snapshot shows the effective factors.
  A slide theme's own explicit factor wins over an inherited target. Node-level
  theme scopes inherit the resolved values. Non-positive or non-finite
  factors fail compilation. No default theme sets a target until measured drift
  justifies one.
- `importTailwindTheme(css)` in `pptx-ui/shadcn` reads `@theme` variables with
  PostCSS (already a dependency) and returns a `TailwindPreset`, the public type
  the utility compiler already accepts. It does not run Tailwind's own
  compiler: that would add `tailwindcss` to the authoring install (ADR 0018),
  and the result would still have to be mapped onto PPTX UI's scales.
  - Lengths convert at 0.75 pt per CSS pixel from a 16 px root, matching the
    shadcn importer. `em` tracking converts at a stated reference size.
  - Browser-only namespaces (breakpoints, animation, easing, blur, perspective,
    aspect ratios, inset, drop and text shadows), translucent colors, weights
    PPTX cannot represent, extra shadow layers and spread each produce a
    diagnostic. Nothing is dropped silently.
  - `@import` is not followed. The point-based preset stays underneath, so
    semantic utilities such as `bg-card` keep working.

## Consequences

- Drift reports can now be acted on per viewer, without lowering the global
  margin that keeps other viewers safe.
- `pptx-ui/shadcn` stays experimental; its name now covers both stylesheet
  importers. A rename can happen before the subpath is promoted.
- Imported presets are data, so the Tailwind compiler's allowlist, precedence
  and diagnostics apply to them exactly as to hand-written presets.
