# Plan 017: Attach portable `file:line` locations in the normal authoring flow

> **Executor instructions**: Make source locations real in the documented CLI
> flow and preserve them through transforms. Portable artifacts must never gain
> absolute paths. Update the index after end-to-end diagnostics pass.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/cli/src/index.ts packages/jsx/src/runtime.ts packages/tailwind/src/transform.ts tests/source-locations.test.mjs tests/author-source-preview.test.mjs`
> Planned hashes: CLI
> `ba1d39a1c19d284082f01e649e64ce87005a6b33b094835cd706580216298f11`,
> JSX runtime
> `879217d1a1b213a40c692b3a1cf70d76accd56466355ad4b40051e1b5827a2e8`,
> Tailwind transform
> `0d491cbea6eb896edefd700d0f7f1abefad13ecd4fe5e151395c18c96900de6f`.

## Status

- **Priority**: P1
- **Effort**: M
- **Risk**: MED
- **Depends on**: 011, 013, 015
- **Category**: bug, dx
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

The README promises diagnostics naming element, ID, and `file:line`, but the
five-minute CLI path transpiles with `ReactJSX`, which calls `jsx/jsxs` without
source metadata. Loading `examples/hello/deck.tsx` currently yields no source on
deck, slide, or text. Source locations must also survive the Tailwind authoring
transform and remain project-relative in portable outputs.

## Current state

- `packages/cli/src/index.ts:107-128` uses `ts.transpileModule` with
  `jsx: ts.JsxEmit.ReactJSX` and an absolute source filename.
- `packages/jsx/src/runtime.ts:109-120` already accepts JSX-dev source metadata.
- `packages/tailwind/src/transform.ts:69-75` reconstructs elements but omits
  existing `source` and `invocation` fields.
- `tests/source-locations.test.mjs:54-65` tests a manually called `jsxDEV`, not
  the documented CLI source loader.
- ADR 0007 requires project-relative portable paths, positive positions, and no
  absolute paths in sidecars.

## Commands you will need

| Purpose       | Command                                                                                                    | Expected on success |
| ------------- | ---------------------------------------------------------------------------------------------------------- | ------------------- |
| Focused tests | `node --test tests/source-locations.test.mjs tests/author-source-preview.test.mjs tests/tailwind.test.mjs` | all pass            |
| Typecheck     | `pnpm exec tsc -b --pretty false --noEmit`                                                                 | exit 0              |
| Full gate     | `npm run bootstrap:local && npm run verify`                                                                | exit 0              |

## Scope

**In scope**: CLI source transpilation/path normalization, JSX source capture,
Tailwind transform metadata preservation, source-location and author-preview
tests, and README wording only if the verified contract needs qualification.

**Out of scope**: arbitrary multi-file bundling, AST write-back expansion,
absolute paths in artifacts, source-map schema changes, or inferring source for
hand-built plain objects.

## Steps

### Step 1: Add an end-to-end failing fixture

Create a temporary single-file `.tsx` deck with an intentional text overflow.
Load it through `loadDeckModule`, compile it, and assert the diagnostic contains
the authored primitive ID plus a non-absolute portable filename and exact line.
Add a Tailwind-wrapped variant and assert source survives the transform.

**Verify**: the new CLI case fails before implementation because source is
absent; the Tailwind case fails if metadata is dropped.

### Step 2: Emit source-aware automatic JSX

Configure the CLI transpiler to call the source-aware runtime for authoring
builds. Normalize the filename before transpilation: use a project-relative path
when the source is within the configured/project working root, otherwise use a
safe basename. Reject or strip absolute paths before portable diagnostics and
sidecars are written. Preserve line and column as positive integers.

Do not rely on Babel-only `_source` internals and do not make development mode a
semantic input to revision hashing.

### Step 3: Preserve metadata through source transforms

Update Tailwind tree reconstruction to carry `source` and `invocation` exactly
as authored while still removing `className`. Add assertions that the metadata
survives normalization, layout, diagnostics, serialization, and transformation.

### Step 4: Prove the public claim

Run the documented example loader, inspect its semantic leaves, and assert they
now have portable locations. Run focused tests, typecheck, and full verification.

## Done criteria

- [ ] A normal `pptx-ui preview/build` single-file TSX diagnostic includes ID and
      exact `file:line`.
- [ ] Tailwind-wrapped nodes retain source/invocation metadata.
- [ ] No portable artifact contains an absolute source path.
- [ ] Source metadata remains excluded from semantic revision hashing.
- [ ] All gates pass and plan 017 is marked `DONE`.

## STOP conditions

Stop if TypeScript cannot emit reliable positions without absolute paths, if the
change alters semantic revisions, or if implementation expands into multi-file
source-map/write-back design.

## Maintenance notes

Every authoring transform must treat source and invocation metadata as immutable
provenance. Add a preservation assertion whenever a new transform is introduced.
