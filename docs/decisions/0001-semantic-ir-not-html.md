# ADR 0001: Semantic presentation IR, not arbitrary HTML

- **Status:** accepted
- **Date:** 2026-08-20

## Decision

PPTX UI uses a presentation-specific semantic tree and fixed-frame layout IR. HTML is a preview renderer, not the canonical authoring format.

## Rationale

Arbitrary HTML/CSS includes layout, effects and browser behaviors that do not map reliably to native PowerPoint objects. Making HTML canonical would force rasterization, fragile object fragmentation or unsupported compatibility promises.

## Consequences

- The public primitive set is intentionally constrained.
- Native editability can be preserved deliberately.
- Browser preview and PPTX rendering can be tested independently.
- New semantics require explicit IR and renderer support.
