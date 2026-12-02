# Plan 018: Replace the deprecated production React evaluator

> **Executor instructions**: Treat this as a compatibility migration, not a
> dependency swap. Establish a red packed-consumer matrix before changing the
> runtime. Update the index only after every declared React version passes.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/react/src/index.ts packages/react/package.json tests/react-authoring.test.mjs scripts/package-smoke.mjs`
> Planned hashes: adapter
> `36df2564d1c9489b97413922262f7ac3daf31c45bbd227b18c7f3ad39e43be74`,
> manifest
> `1b3f34bd3c5154da9587d29d100289b791ce863bb1d0af2edebc6aabbcc8fac6`,
> package smoke
> `bbf0e53be1bccc6de9b1b3118eb318b49e245d9ca6b8fa05797b77d294165914`.

## Status

- **Priority**: P1
- **Effort**: L
- **Risk**: HIGH
- **Depends on**: 013, 014, 015, 017
- **Category**: migration, architecture
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

Real React elements currently execute through `react-test-renderer` in the
production adapter. React documents that package as deprecated, unmaintained,
and liable to break with new internals, while this package declares every React
version `>=18`. React-native authoring is the product identity, so runtime and
peer compatibility need an explicit, tested host-renderer contract.

## Current state

- `packages/react/src/index.ts:379-391` calls `createTestRenderer`, walks
  `ReactTestInstance`, then unmounts.
- `packages/react/package.json` directly depends on React/test-renderer 18.x and
  also declares `react >=18` as a peer, allowing untested future majors and
  possible duplicate React installations.
- `tests/react-authoring.test.mjs` proves hooks, context, and `useMemo` only under
  the workspace's React 18 resolution.
- `scripts/package-smoke.mjs` installs packed packages but exercises only the
  zero-dependency JSX runtime.
- Core and all renderers must remain React-independent.

## Commands you will need

| Purpose       | Command                                                                                      | Expected on success                           |
| ------------- | -------------------------------------------------------------------------------------------- | --------------------------------------------- |
| React tests   | `node --test tests/react-authoring.test.mjs tests/deckspec.test.mjs tests/tailwind.test.mjs` | all pass without deprecation/key warnings     |
| Package smoke | `npm run package:smoke`                                                                      | packed React consumer passes supported matrix |
| Website tests | `pnpm --dir website typecheck && pnpm --dir website test`                                    | all pass                                      |
| Full gate     | `npm run bootstrap:local && npm run verify`                                                  | exit 0                                        |

## Suggested executor toolkit

- Read the official React deprecation notice at
  `https://react.dev/warnings/react-test-renderer` before selecting a runtime.
- If using a custom host renderer, document the exact React/reconciler version
  relationship and keep it behind a private adapter interface.

## Scope

**In scope**:

- `packages/react/src/` production evaluator and private host configuration;
- React package manifest/lockfile;
- React authoring, Tailwind, source-provenance, and packed-consumer tests;
- a new `packages/react/README.md` documenting supported semantics.

**Out of scope**: React dependencies in core/renderers, browser DOM output,
effects that perform I/O, Suspense/network orchestration, server components, or
a general React framework.

## Steps

### Step 1: Freeze the supported React semantics

Add packed-consumer fixtures for the minimum and newest React majors the package
intends to support. Cover function components, fragments, context, `useState`
initial values, `useMemo`, memo, forwardRef, keys, error propagation, Tailwind
tree transforms, and deterministic repeated renders. Assert no deprecation,
duplicate-React, invalid-hook, or key-as-prop warnings.

Effects, async rendering, Suspense, and state updates after initial evaluation
must either have a documented deterministic contract or produce an explicit
unsupported diagnostic. Do not accidentally execute user I/O while compiling.

### Step 2: Introduce a private evaluator boundary

Separate semantic conversion from React execution behind a small internal
interface returning one immutable RawElement. Keep the existing lightweight
plain-object converter for compatibility tests. This makes the production
evaluator replaceable without touching normalization or renderers.

### Step 3: Replace `react-test-renderer`

Implement a dedicated in-memory React host renderer using a version-compatible
published reconciler, or another supported strategy proven by the matrix. Host
instances must retain primitive props, children, key identity, source/invocation
metadata, and transform boundaries without DOM serialization. Remove production
imports and dependencies on `react-test-renderer`.

Move React itself to the correct peer/dev dependency relationship so consumers
use one React instance. Set the peer range to exactly the matrix-proven range;
never leave an open-ended `>=18` claim.

### Step 4: Validate lifecycle and determinism

Render each fixture twice and assert identical DeckSpec/revision output. Confirm
the evaluator disposes its root after success and failure. Add tests for thrown
components and unsupported async behavior with actionable messages.

### Step 5: Verify packed consumers

Extend package smoke to pack/install `@pptx-ui/react` and render a real hook- and
context-based presentation before exporting through Node. Run the entire matrix,
website tests, and full gate.

## Done criteria

- [ ] No production dependency/import of `react-test-renderer` remains.
- [ ] Peer range matches the clean-consumer versions actually tested.
- [ ] Hooks/context/memo/forwardRef/keys/Tailwind/provenance pass deterministically.
- [ ] Unsupported React semantics fail explicitly rather than hanging or dropping
      content.
- [ ] Core and renderer packages remain React-free.
- [ ] All gates pass and plan 018 is marked `DONE`.

## STOP conditions

Stop if no evaluator strategy can support the declared React matrix without
private-version coupling, if two React instances are required, or if the change
would silently run effects/async work. In that case, narrow the public contract
and return for an architecture decision rather than improvising.

## Maintenance notes

React major upgrades require a packed-consumer matrix before widening the peer
range. Treat evaluator warnings as test failures because they are production
authoring warnings, not test noise.
