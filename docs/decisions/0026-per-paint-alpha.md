# ADR 0026: Per-paint alpha, separate from node opacity

- Status: accepted
- Date: 2026-12-10

## Context

`style.opacity` was the only transparency in the style model. It fades a node
and everything it contains, which in PowerPoint means a group effect whose
appearance varies by viewer. Authors who wanted a translucent card behind
opaque text, or muted text, had no native way to say so, and Tailwind's
`bg-primary/50` had nowhere to compile.

## Decision

- Add three alphas, each from 0 to 1, that apply to one paint only:
  `backgroundOpacity` (a surface fill, or a `Shape` fill), `borderOpacity` (a
  border, or a `Shape` stroke) and `colorOpacity` (text color).
- They multiply with `opacity`, which keeps its whole-node meaning.
- PPTX writes them as DrawingML `<a:alpha>` on the paint itself, so children
  stay opaque and every viewer that reads solid fills reads the alpha.
- The HTML preview writes `#RRGGBBAA` or `fill-opacity`/`stroke-opacity`.
- Contrast lint composites each paint with its own alpha.
- Tailwind compiles `bg-`, `text-`, `border-`, `fill-` and `stroke-` color
  utilities with a `/alpha` modifier from the opacity scale or an arbitrary
  `[0–1]` value. A slide background and a `Line` take no alpha modifier and
  report a diagnostic instead.
- Values outside 0–1 fail compilation.

## Consequences

- `opacity` should now be rare in reusable components; prefer the per-paint
  alphas, which are native everywhere.
- Connector paint still accepts only `opacity`.
