# ADR 0002: Yoga behind a layout interface

- **Status:** accepted
- **Date:** 2026-08-20
- **Updated:** 2026-08-23

## Decision

Use Yoga for the production flexbox subset, behind `LayoutEngine`. Keep points as canonical units, disable point-scale rounding and route text through custom measure callbacks. Retain a deterministic static engine for tests, offline callers, and deliberately isolated services.

The Node facade and CLI select Yoga by default. `"static"` is an explicit
selection. A missing Yoga runtime is an error; environment-dependent fallback
would make identical source compile to different geometry without an authored
choice. Studio explicitly selects the static engine inside its terminating
render worker and records that engine in compile statistics.

## Rationale

Yoga solves the mature flexbox mechanics the project should not reimplement casually, while an interface prevents Yoga from becoming the public contract or blocking a future Rust/Wasm engine.

## Consequences

- `@pptx-ui/layout` keeps Yoga as an optional peer; the shipped Node and CLI
  adapters install the tested runtime.
- CSS Grid is implemented as semantic component composition, not Yoga emulation.
- `tests/yoga-flex.test.mjs` runs the real Yoga runtime, compares the supported
  flex subset with the static engine, verifies complete non-geometric
  `LayoutNode` parity, and locks the CLI/Node default to Yoga.
- The static engine is not a claim of full Flexbox equivalence. Differences
  outside the tested subset require an explicit engine choice or diagnostic.
