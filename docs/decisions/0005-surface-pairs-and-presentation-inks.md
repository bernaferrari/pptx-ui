# ADR 0005: Separate semantic surface pairs from presentation inks

- **Status:** accepted
- **Date:** 2026-08-20

## Decision

Theme colors distinguish filled semantic surfaces from readable uses of the same
hue on neutral presentation surfaces.

- `primary` + `primaryForeground` is a surface pair.
- `primaryInk` is a contrast-corrected use of the primary hue for text and fine
  strokes on `background`, `card` and `muted`.
- Accent and status colors follow the same contract.

## Rationale

A brand color can be visually correct as a large fill while being illegible as
small text on a white or dark slide. Mutating the brand color globally to satisfy
text contrast damages the brand; using the surface foreground outside its surface
breaks semantics. Separate ink tokens let components preserve both needs.

## Consequences

- Components must consume complete semantic pairs for filled regions.
- Emphasis text on neutral surfaces uses `*Ink` rather than a raw surface color.
- `createBrandTheme` derives accessible defaults for light and dark modes.
- Explicit brand overrides are preserved and audited by the paint-aware linter.
- Future OKLCH generation may improve palette quality without changing the token
  contract or final sRGB renderer values.
