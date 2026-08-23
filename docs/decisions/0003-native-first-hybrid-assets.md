# ADR 0003: Native-first output with explicit hybrid assets

- **Status:** accepted
- **Date:** 2026-08-20

## Decision

Render meaningful text, shapes, lines and regions as native editable PowerPoint objects. Rasterize only declared or profile-required risky assets and record every conversion.

## Rationale

Flattening slides produces reliable screenshots but destroys the editing contract. Pretending every source feature is natively portable produces broken files. Explicit hybrid output makes the tradeoff inspectable.

## Consequences

- Image nodes have an export policy.
- Compatibility profiles can alter asset preparation.
- Manifests expose conversions.
- Renderers must fail or diagnose unsupported meaningful content.
