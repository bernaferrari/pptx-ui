# Plan 011: Make generated semantic IDs collision-safe

> **Executor instructions**: Follow this plan in order. Run each verification
> command before continuing. Update plan 011 in `plans/README.md` only after all
> done criteria pass.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/core/src/normalize.ts tests/theme-and-jsx.test.mjs tests/lint-and-patch.test.mjs`
> The planned hash for `normalize.ts` is
> `44bb36018e4927860f64817fe43f4687dfe5b36b6909524fa6e6fb7356b7deea`.
> This workspace has no Git metadata; do not initialize Git. Stop if the live ID
> factory no longer matches the excerpt below.

## Status

- **Priority**: P0
- **Effort**: S
- **Risk**: LOW
- **Depends on**: none
- **Category**: bug
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

Normalization currently accepts an explicit `text-1` and then assigns the same
ID to the next implicit text node. IDs address patches, diagnostics, manifests,
source maps, and PowerPoint object names, so ambiguity can mutate or report the
wrong object. The DeckSpec serializer already contains the collision-safe
algorithm that normalization should match.

## Current state

- `packages/core/src/normalize.ts:92-106` increments a per-prefix counter and
  unconditionally adds `${prefix}-${next}` to `used`.
- `packages/core/src/deckspec.ts:81-99` is the repository exemplar: it advances
  the counter in a `while (used.has(id))` loop before returning a generated ID.
- Direct reproduction today returns `['text-1', 'text-1']` for one explicit and
  one implicit sibling text node.
- Preserve AGENTS.md's rule that agents target explicit source IDs; this plan
  only makes generated diagnostic IDs unique.

## Commands you will need

| Purpose       | Command                                                                  | Expected on success |
| ------------- | ------------------------------------------------------------------------ | ------------------- |
| Focused tests | `node --test tests/theme-and-jsx.test.mjs tests/lint-and-patch.test.mjs` | all pass            |
| Typecheck     | `pnpm exec tsc -b --pretty false --noEmit`                               | exit 0              |
| Full gate     | `npm run bootstrap:local && npm run verify`                              | exit 0              |

## Scope

**In scope**:

- `packages/core/src/normalize.ts`
- `tests/theme-and-jsx.test.mjs`
- `tests/lint-and-patch.test.mjs` only if patch-addressing coverage belongs there

**Out of scope**:

- changing the generated-ID string format;
- requiring explicit IDs at the TypeScript type level;
- changing patch schemas, revisions, or public renderer APIs.

## Steps

### Step 1: Add the collision regression

Add a `node:test` case following `tests/theme-and-jsx.test.mjs`. Build a deck
with an explicit `text-1` followed by at least two implicit text nodes. Assert
that normalization yields `text-1`, `text-2`, and `text-3`. Add a second case
where an explicit future value such as `shape-2` is interleaved with implicit
shape nodes.

**Verify**: run the focused tests before the fix; the new assertion must fail
because a duplicate ID is produced.

### Step 2: Reuse the collision-safe allocation rule

Change `createIdFactory` in `normalize.ts` to advance until it finds an unused
candidate, matching `deckspec.ts:81-99`. Keep duplicate explicit IDs as errors.
Do not extract a public helper; a private shared helper is acceptable only if it
reduces duplication without changing package exports.

**Verify**: focused tests pass and the new tests assert that every normalized ID
is unique.

### Step 3: Prove downstream addressing remains stable

If the existing patch test does not cover a tree containing explicit/generated
neighbor IDs, add one assertion that a patch targeting the explicit ID changes
only that node. Avoid patching a generated ID as an authoring recommendation.

**Verify**: `node --test tests/theme-and-jsx.test.mjs tests/lint-and-patch.test.mjs`
passes, followed by the typecheck and full gate.

## Test plan

- Explicit-before-implicit collision for text.
- Explicit future counter value interleaved with implicit shapes.
- Duplicate explicit IDs still fail.
- Patch targeting an explicit ID remains unambiguous.

## Done criteria

- [ ] No normalized deck can contain a generated ID already present in `used`.
- [ ] Duplicate explicit IDs still produce `AuthoringError`.
- [ ] Focused tests, typecheck, and full gate exit 0.
- [ ] Only in-scope files changed.
- [ ] Plan 011 is marked `DONE` in `plans/README.md`.

## STOP conditions

Stop if uniqueness requires changing revision hashing, generated-ID syntax, or
the public patch protocol. Stop if the live DeckSpec factory no longer provides
the collision-safe exemplar described above.

## Maintenance notes

Any future ID factory must reserve explicit IDs before returning implicit ones.
Reviewers should look for counter advancement and uniqueness, not merely a
post-generation duplicate assertion.
