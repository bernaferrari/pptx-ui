# ADR 0033: Node 22.15 floor for published packages

- Status: accepted
- Date: 2026-12-10

## Context

Every published package declared `node >=24.15`, the repository's own
toolchain floor. Node 22 is still a maintained LTS line, and many teams adopt a
new major only after it reaches LTS. The library code targets ES2022 and does
not use a Node 24 API.

## Decision

- The six public packages declare `node >=22.15`. That release added the
  `registerHooks` module API, which the CLI's preview worker uses.
- The repository itself still needs Node 24.15+ or 26+, and pnpm 12, to
  develop, build and test.
- CI builds and packs the packages on Node 24, then installs them on Node 22.
  There it builds a TSX deck through the CLI (with an async component and rich
  text) and calls `toPptx` from a script.
- The template bridge keeps its own runtime check (`>=22.18`) for
  `@office-kit/pptx`.

## Consequences

A Node 24-only API in published code fails the Node 22 job. The full test
suite runs on Node 24 and 26 only, so Node 22 coverage is limited to the
consumer flows above.
