# Roadmap

The roadmap protects the compiler-first product boundary. A WYSIWYG editor is intentionally late.

For the competitive baseline and proposed release benchmarks, see [Where PPTX UI can compete with Figma Slides](research/009-figma-slides-and-portable-authoring.md).

## `0.0.x` — architecture alpha

Delivered:

- semantic JSX plus a React evaluator for supported hooks, context and async components;
- global themes and source-owned patterns;
- optional presentation-safe Tailwind wrapper, point-based preset and strict utility diagnostics;
- accessible semantic surface pairs and presentation-specific ink tokens;
- layout and text-measurement contracts;
- deterministic Yoga-default and explicitly selected static layout paths, with supported-subset differential fixtures;
- native PPTX and HTML renderers with a machine-readable exact/preview-equivalent/native-approximate conformance matrix;
- compatibility profiles and asset normalization;
- diagnostics and manifests;
- paint-aware contrast linting and deterministic layout snapshots/diffs;
- immutable agent patches;
- local source registry and CLI;
- local MCP guide, creation, inspection, compile, lint, patch, preview and export tools;
- live inspection server with automatic reload and artifact endpoints;
- project-relative source locations for direct single-file TSX authoring, including Tailwind and diagnostic propagation;
- bounded Studio scheduling with queue expiry, supersession, terminating render workers, and partial-output cleanup;
- revision-bound source-map sidecars, diff-first literal TSX write-back, and a registered Metric Grid adapter;
- hashed DeckSpec recovery from unchanged PPTX UI-owned files and a bounded foreign-template placeholder bridge;
- five-deck, ten-slide showcase and local render QA;
- focused Tailwind coverage for JSX, React expansion, units, precedence and native primitive props.

## `0.1` — trusted compiler beta

Delivered since the audit (verified 2026-08-25):

- incremental TypeScript transpilation and emitted-module caching for the CLI preview server;
- multi-file TSX loading with relative-import bundling, cycle detection and importer-relative ESM resolution for bare specifiers — conditional `exports` beyond Node's resolver remain open; image imports landed later and stylesheets are refused by design;
- semantic groups whose children export as editable native objects, plus reusable master and placeholder composition;
- native tables with pagination (`rowsPerPage`, split policy) and continued headers;
- richer native charts — area, doughnut and scatter kinds plus stacked series and extra-small sizing;
- connector routing with straight and elbow variants and labels.

Delivered on 2026-12-09:

- deck font registry (`<Deck fonts>`: files, declared fallback, viewer availability), `font/unavailable-in-viewer` lint against the compatibility profile, and viewer font names in PPTX for metric-compatible open families ([ADR 0022](decisions/0022-font-registry-and-viewer-fonts.md));
- line-break drift measurement from any viewer PDF, attached to every verified export in the viewer matrix;
- visual regression baselines for the example decks (`pnpm visual:check`, `pnpm visual:update`), strict on the recording platform and tolerant of anti-aliasing elsewhere;
- accessible slide titles (title placeholders and off-slide titles), chart alt text, decorative images, reading-order lint and manifest accessibility records ([ADR 0023](decisions/0023-accessible-titles-and-reading-order.md));
- content-budget fallbacks: `overBudget="split"`, `fallback` and `chooseByBudget` ([ADR 0024](decisions/0024-content-budget-fallbacks.md));
- CJK, Thai/Lao/Khmer/Myanmar line breaking and right-to-left paragraphs, with dense and multilingual benchmark decks;
- deck loading through tsconfig `paths`, directory imports and raw-TypeScript workspace packages;
- test coverage thresholds in CI;
- Studio scope frozen behind `docs/studio/` ([ADR 0021](decisions/0021-freeze-studio-scope.md)).

Delivered on 2026-12-10:

- public API audit: nine unused `pptx-ui` subpaths removed, a stability tier for every remaining subpath, and checked API reports under `api/` ([ADR 0025](decisions/0025-api-tiers-and-reports.md));
- Changesets in `beta` pre-release mode and a release workflow that publishes all six packages with npm provenance once an `NPM_TOKEN` secret exists;
- a generated [Tailwind utility reference](TAILWIND_REFERENCE.md), checked against the compiler in tests;
- line-break drift measured across all seven gallery decks in Keynote 14.5 (141/145 text nodes exact, every difference in the safe direction), with `pnpm viewers:gallery` wired into the viewer evidence workflow;
- a `chart/image-in-google-slides` diagnostic for profiles that target Google Slides;
- one documented authoring import: examples and guides use `pptx-ui`, and every example deck is type-checked in `pnpm verify` (this caught a `fontWeight: "bold"` that exported as regular weight; non-numeric weights now fail);
- per-paint alpha (`backgroundOpacity`, `borderOpacity`, `colorOpacity`, Tailwind `/alpha` modifiers) exported as native DrawingML alpha ([ADR 0026](decisions/0026-per-paint-alpha.md));
- text contrast over images checked against decoded pixels in Node and browsers, and a host-controlled remote image policy with integrity pins ([ADR 0027](decisions/0027-remote-images-and-image-contrast.md));
- image imports (`import logo from "./logo.png"`) in deck source, and stylesheet imports that fail with guidance;
- a LibreOffice evidence workflow on GitHub-hosted runners for every package change;
- per-target text margins: `textMetrics.targets` sets the safety factors for one compatibility profile ([ADR 0028](decisions/0028-target-text-margins-and-tailwind-theme-import.md));
- a Tailwind v4 `@theme` importer (`importTailwindTheme` in `pptx-ui/shadcn`) that emits a preset for the presentation-safe utility compiler and reports every skipped variable ([ADR 0028](decisions/0028-target-text-margins-and-tailwind-theme-import.md)).

Required:

- publish package scope and naming after availability/trademark review;
- first npm publish (`0.1.0-beta.0`) after adding the `NPM_TOKEN` secret;
- official source registry hosting;
- record line-break drift and title-placeholder behavior in PowerPoint and Google Slides (Keynote is measured);
- run the five-pair developer and account-manager study described in VIEWER_VALIDATION.md;

## `0.2` — Presentation CI

- PowerPoint Windows and macOS render workers;
- Google Slides import and Android screenshot workers;
- Keynote and LibreOffice workers;
- per-viewer screenshot diffs;
- missing-media and object-count checks;
- semantic and visual deck diffs;
- automatic compatibility repair suggestions;
- GitHub pull-request annotations;
- approved-baseline workflow;
- cached render matrix keyed by source revision and compiler version.

## `0.3` — expanded agent runtime

- expand the local MCP surface with governed patch approval and selective recompilation;
- extend direct single-file source locations to multi-file JSX ranges and explicit PPTX object mappings;
- policy engine for locked content, brand tokens and minimum quality;
- patch approval and provenance envelopes;
- provider-independent audit format;
- selective slide recompilation;
- candidate-layout generation and scoring;
- visual evaluator calibrated against human review.

## `0.4` — expanded templates and round trip

- expand bounded theme/master/placeholder inspection beyond the current text and embedded-image bridge;
- broaden the current byte-preservation contract with viewer-backed fixtures;
- bind richer semantic components to corporate placeholders;
- update data and text without rebuilding untouched slides;
- turn inspected template constraints and font metadata into authoring diagnostics;
- grow the owned-source and foreign-template round-trip fixture corpus.

This phase should evaluate OfficeKit/Pagus-style foundations rather than immediately writing a complete OOXML parser from scratch.

## `0.5` — ecosystem

- public/private registries;
- signed registry metadata;
- registry compatibility and quality scores;
- Figma/design-token adapters;
- data connectors for recurring reports;
- framework adapters for Next.js, Vite and common agent SDKs;
- hosted compatibility CI and enterprise policy service.

## `1.x` — visual authoring, only after compiler trust

A visual editor may arrive when the semantic source format, layout behavior and compatibility matrix are stable. It should edit the same source model rather than create a separate opaque document format. Experimental Studio may offer the closed semantic-canvas verb list in [ADR 0009](decisions/0009-semantic-direct-manipulation.md); promotion past experimental still requires compiler trust, proprietary-viewer evidence, and the agent patch protocol.

The durable trust boundaries are [ADR 0007](decisions/0007-compiler-backed-studio.md),
[ADR 0009](decisions/0009-semantic-direct-manipulation.md), the
[capability matrix](studio/STUDIO_CAPABILITIES.md), and the executable Studio,
source-map, compatibility, and viewer suites. Historical delivery notes are not
release evidence.

Potential scope:

- source-aware canvas;
- component property inspector;
- content-budget feedback;
- semantic drag/reorder operations;
- split view between source, semantic tree and render;
- visual diff and target preview.

It should not become a generic PowerPoint clone.

## Rust/Wasm decision gate

Do not rewrite layout or text measurement in Rust preemptively. Consider a Rust/Wasm engine when profiling demonstrates one or more of:

- text/layout throughput is a material bottleneck;
- deterministic cross-runtime behavior is difficult in JavaScript;
- browser and server need the same native core;
- large-deck memory use requires a tighter representation.

Any Rust core must implement the existing typed interfaces and remain independently testable.
