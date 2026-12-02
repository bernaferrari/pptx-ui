# Plan 016: Apply compatibility conversion to data-URL images

> **Executor instructions**: Preserve the defensive image boundary while making
> file and data-URL policies equivalent. Update the index only after ZIP media
> assertions pass.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/render-pptx/src/assets.ts tests/renderers-and-cli.test.mjs docs/COMPATIBILITY.md`
> Planned `assets.ts` hash:
> `de0889b0a6a27b42272fa1edc56a7005de8940afb455617e2364165e7815578d`.

## Status

- **Priority**: P1
- **Effort**: S
- **Risk**: MED
- **Depends on**: 014, 015
- **Category**: bug, security
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

File-based SVG/WebP/AVIF assets follow compatibility profiles, but data URLs
return before `shouldRasterize` is consulted. A portable `safe-raster` SVG data
URL therefore remains SVG and conversions are absent from the manifest. The fix
must convert risky inputs before PptxGenJS without weakening the preflight that
guards known transitive image-parser advisories.

## Current state

- `packages/render-pptx/src/assets.ts:32-42` decodes only a short data prefix.
- `assets.ts:74-80` returns the original data URI without evaluating profile or
  export policy.
- `assets.ts:82-100` correctly converts file assets through Sharp before passing
  them to PptxGenJS.
- `tests/renderers-and-cli.test.mjs:75-147` is the asset/ZIP/security exemplar.
- `docs/COMPATIBILITY.md:29-37` promises the same inspect/convert/record sequence
  for local and data-URL sources.

## Commands you will need

| Purpose        | Command                                        | Expected on success                          |
| -------------- | ---------------------------------------------- | -------------------------------------------- |
| Focused tests  | `node --test tests/renderers-and-cli.test.mjs` | all pass                                     |
| Security audit | `pnpm audit --prod --json`                     | only documented/mitigated advisories or none |
| Full gate      | `npm run bootstrap:local && npm run verify`    | exit 0                                       |

## Scope

**In scope**: `packages/render-pptx/src/assets.ts`, focused renderer tests, and
compatibility docs only if behavior wording needs precision.

**Out of scope**: remote HTTP fetching, new image formats, arbitrary SVG script
execution, changing manifest source redaction, or accepting ICNS/JXL/HEIF bytes
directly into PptxGenJS.

## Steps

### Step 1: Add data-URL policy fixtures

Create minimal SVG and WebP/AVIF fixtures as data URLs. Cover native and portable
profiles plus `safe-raster`. Assert converted flag/media type and ZIP output.
Include disguised risky-container tests proving unconverted native bytes are
still refused before PptxGenJS.

### Step 2: Decode once and apply the same decision table

Refactor preparation around a normalized `{mediaType, bytes}` representation.
For data URLs requiring rasterization, give decoded bytes to Sharp and emit PNG.
For native passthrough, run the defensive signature scan first. Preserve the
original authored data URL as `source` in returned metadata; never log its bytes.

If a decoded-size limit is introduced, use the existing Studio/owned-package
limit vocabulary and add boundary tests; do not invent an unreviewed global
limit that breaks valid library callers.

### Step 3: Verify package media and manifest evidence

Render a deck containing the data-URL fixture and assert the PPTX ZIP contains
PNG, not the risky source type, and the manifest records one conversion for the
correct node. Run security audit and full verification.

## Done criteria

- [ ] File and data-URL assets obey the same compatibility matrix.
- [ ] Converted data URLs reach PptxGenJS only as PNG.
- [ ] Native risky-container preflight remains covered.
- [ ] Manifests record the conversion without exposing new local data.
- [ ] All gates pass and plan 016 is marked `DONE`.

## STOP conditions

Stop if Sharp cannot safely decode a promised format, if conversion would route
the original risky bytes through PptxGenJS, or if the change requires remote
asset fetching.

## Maintenance notes

Future asset formats must implement one policy table independent of transport
(file, data URL, or future bounded cache entry).
