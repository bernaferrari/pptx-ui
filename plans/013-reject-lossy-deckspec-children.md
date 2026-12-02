# Plan 013: Reject semantic children that DeckSpec would discard

> **Executor instructions**: Make React, zero-dependency JSX, and DeckSpec entry
> paths fail consistently on invalid text/notes children. Update the index only
> after parity tests pass.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/core/src/deckspec.ts packages/core/src/normalize.ts tests/deckspec.test.mjs tests/react-authoring.test.mjs`
> Planned hashes: `deckspec.ts`
> `4e593138c818749e7159db96a97ae8c49e70b31d87a28be017ff38d8cf975517`,
> `normalize.ts`
> `44bb36018e4927860f64817fe43f4687dfe5b36b6909524fa6e6fb7356b7deea`.

## Status

- **Priority**: P0
- **Effort**: S
- **Risk**: LOW
- **Depends on**: 011
- **Category**: bug
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

`toDeckSpec` currently converts non-text children of `<Text>` and `<Notes>` to
an empty string and never visits them. A React-authored shape inside text was
reproduced disappearing from both data and structure without a diagnostic. This
violates the repository's strongest invariant: unsupported meaningful content
must fail or diagnose, never vanish.

## Current state

- `packages/core/src/deckspec.ts:102-108` returns `""` for every non-string and
  non-number child.
- `deckspec.ts:149-152` uses that collector for text and notes and skips child
  traversal.
- `packages/core/src/normalize.ts:82-89` is the accepted behavior: it throws
  `AuthoringError("Text elements may only contain strings or numbers.")`.
- `tests/deckspec.test.mjs` checks JSON safety and semantic round-trip;
  `tests/react-authoring.test.mjs` checks real React hooks/context conversion.

## Commands you will need

| Purpose       | Command                                                                                                | Expected on success |
| ------------- | ------------------------------------------------------------------------------------------------------ | ------------------- |
| Focused tests | `node --test tests/deckspec.test.mjs tests/react-authoring.test.mjs tests/registry-and-react.test.mjs` | all pass            |
| Typecheck     | `pnpm exec tsc -b --pretty false --noEmit`                                                             | exit 0              |
| Full gate     | `npm run bootstrap:local && npm run verify`                                                            | exit 0              |

## Scope

**In scope**: `packages/core/src/deckspec.ts`, a private core helper if useful,
`tests/deckspec.test.mjs`, `tests/react-authoring.test.mjs`.

**Out of scope**: supporting rich inline text runs, flattening shapes into text,
changing DeckSpec schema version, or allowing nested semantic nodes in notes.

## Steps

### Step 1: Add lossy-tree regressions

Add direct JSX and real React cases where `<Text>` contains a `<Shape>`, plus a
`<Notes>` case containing a semantic element. Assert conversion throws a named
authoring error containing the owning element/id when available. Also assert
strings, numbers, arrays of text, and ignored booleans retain current behavior.

**Verify**: invalid-child tests fail before the fix because conversion succeeds.

### Step 2: Align serialization validation with normalization

Replace the permissive DeckSpec collector with the normalization contract. Reuse
a private core helper if that prevents future drift, but do not add a public API.
Ensure the error remains source-aware when a `SourceLocation` is present and no
partial DeckSpec is returned.

**Verify**: focused tests pass; valid JSX and React documents remain semantically
equivalent.

### Step 3: Run all schema and patch regressions

Run `tests/schema-contracts.test.mjs` and `tests/lint-and-patch.test.mjs` in
addition to the focused command, then typecheck and full verification.

## Done criteria

- [ ] Text/notes semantic children cannot disappear during `toDeckSpec`.
- [ ] Direct JSX, React, and normalize paths reject the same invalid shapes.
- [ ] Valid text arrays and numeric children still round-trip.
- [ ] No DeckSpec schema/version change was introduced.
- [ ] All gates pass and plan 013 is marked `DONE`.

## STOP conditions

Stop if handling the regression would require rich-text schema design or a
DeckSpec migration. Reject invalid input in this plan instead of expanding the
document model.

## Maintenance notes

When rich text is designed, replace this rejection only through an explicit IR,
renderer, compatibility, and schema contract—not another permissive collector.
