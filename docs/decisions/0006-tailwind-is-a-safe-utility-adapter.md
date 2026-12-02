# ADR 0006: Tailwind is a presentation-safe utility adapter

- Status: accepted
- Date: 2026-08-20

## Context

Developers familiar with Tailwind expect a compact `className` authoring option, and React
Email demonstrates that a target-specific Tailwind boundary can improve adoption. A naive
PPTX implementation could compile arbitrary Tailwind CSS, inspect the browser result and
translate it into presentation objects.

That would make browser behavior the de facto source of truth and would recreate the exact
compatibility problems PPTX UI is intended to remove. PowerPoint has no CSS cascade,
runtime viewport, pseudo-elements, hover state, intrinsic browser layout or complete mapping
for CSS effects.

## Decision

PPTX UI provides `@pptx-ui/tailwind` as an optional tree transform with a React Email-style
`<Tailwind config={...}>` boundary.

The adapter:

- compiles an explicit static utility allowlist directly to PPTX UI style properties;
- uses presentation points and semantic theme tokens;
- applies utilities left to right;
- lets explicit typed `style` props win;
- rejects unsupported browser variants and unknown utilities by default;
- expands aliases and project-owned utilities without a CSS runtime;
- transforms after user components are expanded by the React adapter;
- removes `className` before semantic normalization.

The core compiler rejects any non-empty `className` that reaches normalization. Silent style
loss is not allowed.

## Consequences

### Positive

- Familiar authoring syntax without making HTML or CSS canonical.
- Deterministic mapping to native presentation objects.
- Better error messages than parsing generated CSS after the fact.
- Semantic theme references remain intact.
- Small runtime and dependency surface.
- The Tailwind layer can evolve independently of the semantic IR.

### Negative

- The supported class set is smaller than browser Tailwind.
- Existing web components cannot be copied unchanged.
- Tailwind plugins that emit arbitrary CSS are not automatically supported.
- The project must maintain utility documentation and compatibility tests.

## Future option

A bridge may import Tailwind v4 theme variables, token namespaces or candidate metadata
through official compiler APIs. Such a bridge may help projects reuse their existing design
tokens, but generated CSS declarations must still be translated through PPTX UI's supported
semantic property set. CSS will remain an input convenience, not the presentation source of
truth.

## Importing an existing brand palette

The optional Tailwind adapter can read a shadcn stylesheet as build-time input. Select one palette and resolve its color and radius variables into the existing semantic tokens. HTML and PPTX receive the same point lengths and opaque sRGB values. A caller can explicitly select a background for compositing translucent colors. The importer reports each such conversion. Selectors, interaction state and the web cascade belong to the source application.

Native color props may use an unprefixed semantic color name. Three- and six-digit hex literals retain precedence. A typed token reference disambiguates any key, and an unknown name raises an error.
