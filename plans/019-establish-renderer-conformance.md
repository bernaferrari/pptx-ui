# Plan 019: Make renderer parity an explicit tested contract

> **Executor instructions**: Distinguish exact parity from unavoidable preview
> approximation. Fix supported property gaps and qualify claims where native
> viewer behavior cannot be reproduced. Update the index after visual and
> structural fixtures pass.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/render-html/src/renderer.ts packages/render-pptx/src/renderer.ts tests/renderers-and-cli.test.mjs tests/native-table-chart.test.mjs README.md docs/COMPATIBILITY.md`
> Planned renderer hashes: HTML
> `df99d4aa0b063ea6b3b08504ada10470ce5a5430cec32538ef31e2b4f5f9b354`,
> PPTX
> `8f20bc82db9189ad61108017f5d9a93ff5d2fb752b5ef6398f37a3338ea4e37c`.

## Status

- **Priority**: P1
- **Effort**: L
- **Risk**: MED
- **Depends on**: 012, 014, 016, 017
- **Category**: architecture, tests
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

Both renderers consume the same fixed LayoutDeck, which is a strong base, but
supported visuals still diverge. HTML renders `arc` as a default rectangle,
omits line arrowheads, hardcodes table defaults, and hand-draws charts without
honoring all legend positions. Authors cannot use the preview as an approval
surface until exact and approximate features are named and tested.

## Current state

- `packages/render-html/src/renderer.ts:72-93` has no arc implementation.
- `renderer.ts:148-150` emits an SVG line without begin/end arrows.
- `renderer.ts:164-191` uses hard-coded table colors/spacing rather than the
  native renderer's deck-theme defaults.
- `renderer.ts:287-316` records `legendPos` as data but does not lay out the
  legend at that position.
- `packages/render-pptx/src/renderer.ts:162-193`, `244-308` emits native shapes,
  arrows, tables, and charts through PptxGenJS.
- Existing tests verify object structure and basic HTML markers, not a complete
  property-by-property conformance matrix.

## Commands you will need

| Purpose        | Command                                                                                                       | Expected on success                           |
| -------------- | ------------------------------------------------------------------------------------------------------------- | --------------------------------------------- |
| Focused tests  | `node --test tests/renderers-and-cli.test.mjs tests/native-table-chart.test.mjs tests/viewer-matrix.test.mjs` | all pass                                      |
| Visual example | `npm run visual:example`                                                                                      | LibreOffice render exits 0; montage generated |
| Full gate      | `npm run bootstrap:local && npm run verify`                                                                   | exit 0                                        |

## Scope

**In scope**: both renderer implementations, a new renderer-conformance fixture
and tests, visual-example support, manifest/diagnostic classification if needed,
README and compatibility claim wording.

**Out of scope**: pixel identity across proprietary viewers, browser CSS as
canonical layout, rasterizing semantic content, arbitrary PowerPoint features,
or rebuilding native charts as fixed SVG images.

## Steps

### Step 1: Define the conformance matrix

Create one machine-readable fixture covering every current primitive and public
visual property: backgrounds, borders, radius, shadow, opacity, rotation, all
shape kinds, line dash/arrows, image fit, text alignment/overflow, tables, and
bar/line/pie charts with every legend position. Classify each property as:

- `exact-layout`: same frame/resolved semantic value;
- `preview-equivalent`: visually equivalent implementation is required;
- `native-approximate`: HTML is an explicit schematic preview;
- `unsupported`: compilation must diagnose or fail.

No supported property may be absent from the matrix.

### Step 2: Fix deterministic HTML gaps

Implement SVG/CSS arc geometry, line markers for both arrow ends, theme-derived
table defaults, and actual chart legend placement. Use the already-resolved
LayoutDeck values; do not add layout logic or inspect PowerPoint internals.

### Step 3: Test semantic and visual parity

For exact/preview-equivalent rows, assert corresponding HTML attributes/SVG and
PPTX OOXML/native object properties. Render the fixture through LibreOffice and
capture a deterministic montage/baseline under the established visual-test
workflow. Native-approximate rows must emit visible proof/manifest metadata so
Studio cannot imply exactness.

### Step 4: Align product claims

Change “preview matches the artifact” to the strongest statement the matrix
proves. Explain that layout and semantic values are compiler-identical while
native tables/charts and viewer typography may be approximate until viewer CI.
Keep the native-editability promise.

### Step 5: Run verification

Run focused tests, visual example, docs check, and full gate. Inspect the montage
for obvious missing objects; record viewer status as LibreOffice-verified and
PowerPoint/Slides/Keynote unverified unless real evidence exists.

## Done criteria

- [ ] Every public primitive/property has a conformance classification.
- [ ] Arc, arrows, table theme defaults, and legend positions are implemented or
      explicitly diagnosed/classified.
- [ ] Exact rows have HTML and OOXML assertions.
- [ ] Approximate native features are labeled in artifacts/product copy.
- [ ] Visual and full gates pass; plan 019 is marked `DONE`.

## STOP conditions

Stop if parity would require making HTML canonical, rasterizing editable
content, or claiming proprietary-viewer evidence that was not actually run.

## Maintenance notes

Adding a primitive or renderer property requires updating this matrix in the
same change. A shared LayoutDeck prevents geometry drift; it does not by itself
prove visual parity.
