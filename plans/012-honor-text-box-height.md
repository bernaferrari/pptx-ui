# Plan 012: Make truncate and clip honor text-box height

> **Executor instructions**: Follow each step and retain the no-silent-overflow
> contract. Update the plan index only after the full gate passes.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/text/src/base.ts tests/text-and-layout.test.mjs tests/text-honesty.test.mjs`
> Planned `base.ts` hash:
> `775be7711ac913da3ea3deed0c3cf70c31579deea08a4508c76124d4e319adce`.
> There is no Git metadata; compare hashes and stop on semantic drift.

## Status

- **Priority**: P0
- **Effort**: S
- **Risk**: MED
- **Depends on**: none
- **Category**: bug
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

`truncate` and `clip` currently clear `overflowed` after limiting only by
`maxLines`. If height is the limiting constraint, many lines remain and strict
lint approves text that visibly exceeds its PowerPoint box. The fix must derive
line capacity from both authored limits and actual geometry without shrinking
below `minFontSize`.

## Current state

- `packages/text/src/base.ts:30-45` correctly includes natural height in `fits`.
- `base.ts:74-85` slices only to `measured.maxLines`; absent `maxLines` means no
  height-based slicing and both policies force `overflowed = false`.
- A 40pt-wide, 10pt-high, 20pt text box reproduced 14 emitted lines, 336pt
  measured height, `truncated: true`, and `overflowed: false`.
- `tests/text-and-layout.test.mjs` is the focused measurer-test exemplar;
  `tests/text-honesty.test.mjs` covers geometry and diagnostics.

## Commands you will need

| Purpose       | Command                                                                  | Expected on success |
| ------------- | ------------------------------------------------------------------------ | ------------------- |
| Focused tests | `node --test tests/text-and-layout.test.mjs tests/text-honesty.test.mjs` | all pass            |
| Typecheck     | `pnpm exec tsc -b --pretty false --noEmit`                               | exit 0              |
| Full gate     | `npm run bootstrap:local && npm run verify`                              | exit 0              |

## Scope

**In scope**:

- `packages/text/src/base.ts`
- `tests/text-and-layout.test.mjs`
- `tests/text-honesty.test.mjs`

**Out of scope**:

- viewer-specific PowerPoint text margins;
- changing the public overflow-policy names;
- reducing font size below `minFontSize`;
- changing Skia font discovery.

## Steps

### Step 1: Characterize vertical capacity

Add tests for `truncate` and `clip` with no `maxLines`, with a height that fits
exactly two lines, and with a height smaller than one line. Add combinations
where `maxLines` is smaller and larger than height-derived capacity. Assert
emitted lines, returned height, `truncated`, and `overflowed`.

The required contract is:

- effective capacity is the minimum of `maxLines` and the number of full lines
  that fit the box;
- `truncate` adds an ellipsis only when at least one line fits;
- a box that cannot fit one full line remains an explicit overflow instead of
  silently returning success or dropping all content;
- `clip` may remove non-fitting lines but must not claim success when even its
  first emitted line exceeds the box.

**Verify**: the height-only regression tests fail before implementation.

### Step 2: Centralize the effective line limit

In `BaseTextMeasurer.measure`, compute a height-derived line count from chosen
font size, line height, vertical safety, and request height. Combine it with
`maxLines` once, then use that limit in truncate and clip branches. Recalculate
the returned geometry and overflow state after slicing. Protect finite-number,
zero-height, and epsilon behavior explicitly.

**Verify**: focused tests pass under both heuristic and any existing Skia-backed
cases.

### Step 3: Verify compiler diagnostics

Add or extend a compile-level fixture showing that an impossible-height
truncate/clip node cannot produce a clean strict result. Keep ordinary handled
truncation represented by `truncated: true` without turning every intentional
truncate into an error.

**Verify**: focused tests, typecheck, then full gate all pass.

## Done criteria

- [ ] Emitted text never reports a height larger than its box while also
      reporting `overflowed: false`.
- [ ] Height and `maxLines` combine deterministically.
- [ ] Impossible one-line geometry produces a diagnostic.
- [ ] Minimum font-size behavior is unchanged.
- [ ] All verification commands exit 0 and plan 012 is marked `DONE`.

## STOP conditions

Stop if the required behavior would silently discard all non-empty text, change
the public meaning of `truncate`, or require viewer-specific margin policy.

## Maintenance notes

Future target-aware margin work must feed a constraint into this calculation,
not bypass it in a renderer. Review returned geometry and status flags together.
