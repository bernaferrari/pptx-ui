# First two weeks: implemented alpha

This document records the scope completed in the architecture alpha. It is a delivery log, not a claim that the library is production-ready.

## Week 1 — compiler foundations

### Day 1: product boundary and invariants

- Defined the product as presentation infrastructure, not an AI slide editor.
- Chose semantic JSX as the authoring surface and a renderer-independent IR as the source of truth.
- Standardized geometry on points.
- Defined native editability, explicit compatibility profiles and no-silent-overflow as core invariants.

### Day 2: semantic core

- Added typed raw elements and primitive props.
- Added deck, slide, box, text, shape, line, image and notes primitives.
- Added stable explicit IDs plus deterministic generated IDs.
- Added normalized deck and fixed-frame layout IR types.

### Day 3: global theming

- Added a complete semantic default theme.
- Added deep theme extension and scoped cascading.
- Added token references for colors, fonts, radii and shadows.
- Added typography roles and theme-level text safety policy.
- Added surface/foreground pairs plus presentation-specific `*Ink` tokens for
  readable brand emphasis on neutral slide surfaces.
- Added automatic light/dark neutral derivation, semantic status pairs, explicit
  brand overrides and contrast summaries.
- Added `createBrandTheme`, Research Teal and Midnight themes.

### Day 4: authoring runtimes

- Added a zero-dependency automatic JSX runtime.
- Added rows, columns, stacks and a deterministic semantic grid.
- Added a React 18.3 element-tree adapter. Its current private synchronous
  evaluator supports pure components, fragments, memo, forwardRef, context, and
  render-time hooks; effects, Suspense, class components, and async components
  fail explicitly.

### Day 5: text system

- Added a pluggable `TextMeasurer` contract.
- Added Skia and heuristic implementations.
- Added Unicode grapheme-aware wrapping.
- Added shrink, truncate, clip and error policies.
- Added minimum size, maximum lines and viewer safety factors.

## Week 2 — layout, output and agent infrastructure

### Day 6: layout engines

- Added a deterministic dependency-free static layout engine.
- Added an optional Yoga adapter behind `LayoutEngine`.
- Configured the Yoga path for point units, measure callbacks, gaps, min/max constraints and disabled point-scale rounding.
- Kept CSS Grid outside the Yoga contract.

### Day 7: native renderers

- Added native PPTX text, boxes, shapes, lines, images, notes and metadata.
- Preserved semantic IDs as PowerPoint object names.
- Added standalone HTML inspection rendering.
- Added a semantic manifest.

### Day 8: compatibility and linting

- Added native, PowerPoint-safe, Google Slides-safe and portable profiles.
- Added SVG/WebP/AVIF to PNG normalization for safe profiles.
- Added diagnostics for overflow, bounds, negative dimensions, suspicious overlap, small text and missing image alt text.
- Added paint-order-aware text contrast checks with alpha compositing for known
  native surfaces and conservative handling of unknown image pixels.
- Added explicit `allowOutside` and `allowOverlap` escape hatches.

### Day 9: polished component layer

- Added source-owned presentation primitives.
- Added content budgets.
- Added hero, metric-grid, pipeline, theme-system, compatibility and evidence-gap-contribution patterns.
- Rebuilt the problematic LGPD/GDPR final-slide concept as a clean pattern with native shapes only.
- Added an eight-slide showcase with zero current diagnostics, including a direct optional Tailwind authoring example.

### Day 10: agents, registry and delivery quality

- Added immutable typed deck patches with revision checks, audit entries and generated inverse patches.
- Added JSON-safe serialized insertion/replacement payloads, exact patch replay and
  layout snapshots/diffs keyed to the source revision.
- Added a source registry schema, loader, dependency resolver and safe installer.
- Added CLI commands for build, lint, inspect, snapshot, diff, registry validation
  and component installation.
- Added a loopback-first live preview server with rebuild-on-change, automatic
  browser reload and fixed artifact endpoints.
- Added architecture, theming, compatibility, agent and roadmap documentation.
- Added focused tests, verification scripts, a repeatable compiler benchmark,
  visual rendering and source packaging.

## Alpha.2 refinement after the initial delivery

- Added `className` to presentation primitives as an authoring-only extension point.
- Added `@pptx-ui/tailwind` with a React Email-style `<Tailwind config={...}>` wrapper.
- Added a point-based preset, semantic color/font/radius/shadow mappings and project theme extensions.
- Added static flex, spacing, sizing, positioning, typography, overflow, image-fit and native paint utilities.
- Added source-owned aliases, custom utilities, arbitrary point/unit values and a zero-dependency `cn` helper.
- Added strict diagnostics for responsive, state, dark-mode and unknown browser-only classes.
- Added a React tree-transform boundary so classes inside pure source-owned React components resolve after component expansion.
- Made unresolved `className` a compiler error rather than silently dropping styles.
- Added focused tests and documented the architecture decision in ADR 0006.

## Alpha.3 correctness and operational hardening

- Made generated semantic IDs collision-safe and rejected semantic children
  that DeckSpec could not preserve.
- Made truncate and clip policies honor both text-box width and height without
  shrinking below the declared minimum.
- Installed real Yoga in the shipped Node/CLI paths, made Yoga the deterministic
  default, removed implicit environment fallback, and added supported-subset
  geometry plus complete `LayoutNode` semantic parity tests against static.
- Added project-relative `file:line` provenance for direct single-file TSX,
  preserved it through Tailwind and sidecars, and reduced out-of-root paths to a
  safe basename.
- Applied compatibility conversion and media-signature checks equally to local
  files and data URLs while redacting encoded payloads from manifests.
- Replaced the deprecated React test renderer with the private React 18.3
  evaluator documented in ADR 0010.
- Added the renderer conformance matrix and fixtures for exact layout,
  preview-equivalent structures, and native-approximate behavior.
- Bounded Studio's pending queue, expired queued work, superseded stale pending
  revisions, and moved rendering into workers that are terminated on timeout or
  service close with partial-output cleanup.

## Acceptance criteria

| Criterion                                           | Alpha status                                                                                    |
| --------------------------------------------------- | ----------------------------------------------------------------------------------------------- |
| Semantic JSX source                                 | Implemented                                                                                     |
| Renderer-independent IR                             | Implemented                                                                                     |
| Global semantic theme                               | Implemented                                                                                     |
| Scoped theme overrides                              | Implemented                                                                                     |
| Optional presentation-safe Tailwind authoring       | Implemented and exercised                                                                       |
| Pluggable layout                                    | Implemented                                                                                     |
| Yoga adapter                                        | Implemented and exercised as the CLI/Node default                                               |
| Explicit dependency-free static engine              | Implemented, exercised, and compared on the supported subset                                    |
| Measured text and overflow diagnostics              | Implemented                                                                                     |
| Native editable PPTX                                | Implemented for current primitives                                                              |
| HTML preview                                        | Implemented                                                                                     |
| Live reload inspection server                       | Implemented for compiled JavaScript and single-file `.tsx` / `.ts` decks                        |
| Portable source-aware TSX diagnostics               | Implemented for direct single-file loading; multi-file graphs still require an external bundler |
| Safe SVG conversion                                 | Implemented                                                                                     |
| Semantic manifest                                   | Implemented                                                                                     |
| Paint-aware contrast diagnostics                    | Implemented for known native surfaces                                                           |
| Deterministic layout snapshots and semantic diffs   | Implemented                                                                                     |
| Source-owned registry                               | Implemented locally                                                                             |
| JSON-safe typed agent patches and undo              | Implemented                                                                                     |
| Renderer conformance matrix                         | Implemented for compiler/renderer contracts; not proprietary-viewer evidence                    |
| PowerPoint/Slides/Keynote proprietary render matrix | Not yet implemented                                                                             |
| Native charts and tables                            | Implemented with native-approximate preview classification                                      |
| Routed diagrams                                     | Not yet implemented                                                                             |
| Arbitrary PPTX import/round trip                    | Not yet implemented                                                                             |
| Experimental semantic Studio                        | Implemented behind the ADR 0009 closed verb set; pixel WYSIWYG remains out of scope             |

## What the alpha proves

The architecture can produce a polished, multi-slide presentation from reusable
semantic components while keeping text and meaningful shapes editable, detecting
structural and contrast problems before export, preserving a source-revision trail
and recording compatibility conversions.

## What it does not prove

The alpha does not prove pixel-identical rendering across PowerPoint, Google
Slides, Keynote, and LibreOffice. PowerPoint, Google Slides, and Keynote remain
unverified without their proprietary viewer matrix. Static/Yoga agreement is
tested only for the declared supported flex subset; it is not a claim that the
static engine implements every Yoga or Flexbox edge case.
