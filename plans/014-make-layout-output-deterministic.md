# Plan 014: Make layout selection and LayoutNode output deterministic

> **Executor instructions**: Preserve `LayoutEngine` as the abstraction. Fix
> engine selection and semantic parity; do not rewrite layout. Update the index
> only after complete-node differential tests pass.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/layout/src/static.ts packages/layout/src/yoga.ts packages/pptx-ui/src/index.ts packages/cli/src/index.ts packages/layout/package.json packages/pptx-ui/package.json packages/cli/package.json tests/yoga-flex.test.mjs`
> Planned source hashes are `static.ts`
> `76d5aacbd6f638f18dbdbd64ae2382dfd9b422b87311480af10d3404e5d4af3b`,
> `yoga.ts` `02cedf3aa8babfe3b8a72b396e450c4032ffb9593f016d189b640d05f25ab408`,
> `node/index.ts` `5ca1f295935a91e423acc22fee9737952ffe2ce1a27e62594457516d48d5c72e`,
> and `cli/index.ts` `ba1d39a1c19d284082f01e649e64ce87005a6b33b094835cd706580216298f11`.

## Status

- **Priority**: P0
- **Effort**: M
- **Risk**: MED
- **Depends on**: 011, 012, 013
- **Category**: bug, architecture
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

The same source currently produces different native styling depending on the
layout engine: a shape using style background/border keeps fill/stroke under the
static engine and loses them under Yoga. Node and CLI also substitute static
layout when Yoga is unavailable, even for explicit `layout: "yoga"`. Reproducible
presentation output requires both deterministic engine selection and identical
non-geometric LayoutNode semantics.

## Current state

- `packages/layout/src/static.ts:243-299` creates complete `LayoutNode` values and
  falls back from shape props to computed background/border styles.
- `packages/layout/src/yoga.ts:282-370` duplicates node decoration but omits those
  shape fallbacks.
- `packages/pptx-ui/src/index.ts:130-139` and `packages/cli/src/index.ts:148-156`
  catch Yoga load failures and return `StaticLayoutEngine`.
- `tests/yoga-flex.test.mjs:460-487` compares frames only.
- ADR 0002 requires Yoga behind `LayoutEngine`, point units, custom text measure,
  and a deterministic static fallback. Keep that decision.

## Commands you will need

| Purpose       | Command                                                                                                                                                    | Expected on success |
| ------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------- |
| Focused tests | `PPTX_UI_SCRATCH="$(mktemp -d /tmp/pptx-ui-layout.XXXXXX)" node --test tests/yoga-flex.test.mjs tests/tailwind.test.mjs tests/native-table-chart.test.mjs` | all pass            |
| Package smoke | `npm run package:smoke`                                                                                                                                    | exit 0              |
| Full gate     | `npm run bootstrap:local && npm run verify`                                                                                                                | exit 0              |

## Scope

**In scope**:

- `packages/layout/src/static.ts`, `packages/layout/src/yoga.ts`, and a new
  private shared LayoutNode-decoration module under `packages/layout/src/`;
- Node/CLI engine resolution and package manifests;
- `pnpm-lock.yaml` only if dependency metadata changes;
- `tests/yoga-flex.test.mjs` and focused renderer/Tailwind tests.

**Out of scope**: changing point geometry, replacing Yoga, adding CSS Grid,
changing static layout algorithms beyond parity defects, or Rust/Wasm work.

## Steps

### Step 1: Expand differential tests to complete nodes

Add a fixture covering text visuals, styled shape fallbacks, explicit shape
props, lines/arrows, image metadata, table cell colors, chart palette/legend,
source locations, and child ordering. Compare normalized complete LayoutNode
semantics with frame tolerances only for numeric geometry. The current styled
shape case must fail under Yoga before implementation.

### Step 2: Centralize non-geometric node decoration

Extract one private function that decorates a normalized node plus computed
frame into its text/shape/line/image/table/chart LayoutNode fields. Both engines
must call it. Keep Yoga responsible only for geometry extraction and Static only
for static geometry.

**Verify**: complete-node differential fixtures pass for both engines.

### Step 3: Make production engine availability explicit

Keep `@pptx-ui/layout` independently usable with optional Yoga. Make the public
Node and CLI packages install the runtime needed by their documented Yoga
default, or choose one explicit documented default that cannot vary by ambient
dependencies. An explicit `layout: "yoga"` must throw a named actionable error
if Yoga cannot load; it must never substitute a different engine. Record the
selected engine in diagnostics/stats as today.

If adding Yoga to Node/CLI dependencies creates duplicate incompatible runtimes,
stop and report instead of pinning divergent versions.

### Step 4: Verify packed consumers

Extend package smoke so a clean consumer exercises the documented default and
explicit static/Yoga selection. Then run focused tests, package smoke, and full
verification.

## Done criteria

- [ ] Static and Yoga emit equivalent non-geometric LayoutNode data.
- [ ] Styled shapes retain fill, stroke, and width in both engines.
- [ ] Explicit Yoga selection never silently becomes Static.
- [ ] A clean packed consumer receives the documented default engine.
- [ ] Full verification passes and plan 014 is marked `DONE`.

## STOP conditions

Stop if dependency installation would violate the Node >=20 contract, if parity
requires changing authored semantics, or if a viewer-specific renderer choice is
being moved into layout.

## Maintenance notes

Every new primitive/property needs a complete-node differential fixture. Frame
parity alone is insufficient because renderers consume all resolved visuals.
