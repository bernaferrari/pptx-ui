# ADR 0025: Stability tiers and checked API reports

- Status: accepted
- Date: 2026-12-10

## Context

The six public packages exposed 43 subpath exports between them, 27 of them
in `pptx-ui` alone. Nine `pptx-ui` subpaths had no consumer anywhere in the
workspace, examples, docs or tests: `./components/blocks` and
`./components/target-composition` duplicated `./components`, `./tailwind` and
`./testing` re-exported `@pptx-ui/core`, and `./layout/static`,
`./text/heuristic`, `./text/canvas`, `./render-pptx/browser` and
`./render-html/browser` exposed implementation files behind the browser entry.
Nothing recorded which of the remaining subpaths users may rely on, and a
change to a public name showed up in review only if someone noticed it.

## Decision

- Remove the nine unused subpaths before the first npm release.
- Every subpath in every public package carries one tier in
  `api/stability.json`:
  - `stable`: semver applies from `0.1`;
  - `experimental`: may change in a minor release, documented in its guide;
  - `internal`: used by PPTX UI's own Studio, CLI or MCP, with no compatibility
    promise.
- `scripts/api-report.ts` writes `api/<package>.api.md`: each subpath, its tier
  and every exported name with its declaration kind, read from tsc's emitted
  `.d.ts` files. TypeScript 7 has no JavaScript compiler API, so the generator
  follows `export` statements in declaration output.
- `tests/api-surface.test.mjs` fails when a subpath has no tier, when a tier
  names a removed subpath, when a report is stale, or when a report misses a
  name the built module exports at runtime. The last check keeps the
  declaration parser honest.

- `api/stable-declarations.api.md` records the emitted declarations reachable
  from stable entry points, once per file. This catches signature, overload
  and property changes even when the exported names stay the same. It also
  records supporting declarations, so a diff requires review and does not
  automatically mean an incompatible change. External packages stay outside
  this snapshot. Browser and Node entry points must remain mutually assignable.

## Consequences

- Adding, renaming or removing a public name requires running
  `pnpm api:report` and committing the reviewed diff.
- A new subpath needs a tier before CI passes.
- Promoting an `experimental` subpath to `stable` is a one-line diff that
  reviewers can see.
- Type-only names whose kind cannot be resolved through a third-party module
  are reported as `value`; today only `@pptx-ui/react`'s `Fragment` re-export.
