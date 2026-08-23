# Changelog

## Unreleased

### Added

- `pptx-ui preview <deck.tsx>` loads a source deck (`.tsx` / `.ts` / `.jsx`), compiles it, and serves the HTML artifact plus `/deck.pptx` and proof sidecars. `pptx-ui dev` remains an alias. Single-file only; relative TypeScript imports fail loudly.

### Changed

- README and the local website now lead with compose → preview the compiled artifact. Studio is documented as an optional compiler client.

## 0.0.0-alpha.3 - 2026-08-21

The first compiler-backed local visual Studio for semantic, source-owned slides.

### Added

- A Vite + React + strict TypeScript Studio with direct semantic editing, undo/redo, wide/standard/portrait targets, real compiler previews, Proof and Code views, and six authenticated export artifacts.
- IndexedDB drafts, recovery, explicit two-tab conflict handling, validated DeckSpec import/export, and lossless reopening of PPTX UI-owned PowerPoint files.
- A deliberately bounded foreign-PPTX template bridge for masters and placeholders that preserves the original and unknown OOXML parts.
- Stable source maps, canvas-to-semantic selection, deterministic primitive TSX generation, and preview-first literal-only TSX write-back.
- Actionable diagnostic guidance, disabled-by-default content-free product metrics, Studio smoke/benchmark/package checks, Axe browser coverage, and one `pnpm release:check` gate.

### Changed

- Studio compilation now runs behind an authenticated loopback service with expiring run artifacts, strict security headers, defensive image/package validation, and no browser access to filesystem paths.
- The starter deck composes from one immutable semantic source into explicit wide, standard, and portrait layouts while retaining stable content identity.
- All public workspace packages and CLI/MCP version surfaces now report `0.0.0-alpha.3`.

### Known boundaries

- Arbitrary foreign PowerPoint reconstruction is not supported. Foreign files use the explicit template/placeholder bridge; DeckSpec and PPTX UI-owned files are the lossless tiers.
- The visual Studio focuses on semantic content, patterns, targets, and proof. It is not yet a freeform coordinate editor or real-time cloud collaboration suite.

## 0.0.0-alpha.2 - 2026-08-20

Optional presentation-safe Tailwind authoring and API hardening.

### Added

- `@pptx-ui/tailwind` with a React Email-style `<Tailwind config={...}>` wrapper.
- A point-based preset with semantic theme colors, fonts, radii, shadows and a 4pt spacing rhythm.
- Static utilities for flex layout, spacing, sizing, positioning, typography, text-overflow policy, surfaces, image fitting and native shape/line paint.
- Project presets, theme extensions, source-owned aliases, custom utilities, arbitrary physical units and the zero-dependency `cn` helper.
- A tree-transform boundary in the React adapter so classes inside pure source-owned components resolve after component expansion.
- Twelve focused Tailwind tests and a seventh showcase slide authored with utility classes.
- Tailwind architecture documentation and ADR 0006.

### Changed

- Presentation primitives now accept authoring-only `className` values.
- Unresolved `className`, unsupported variants and unknown utilities fail loudly by default.
- Explicit typed `style` props have documented final precedence over utilities.
- CLI and workspace packages now report `0.0.0-alpha.2`.

### Fixed

- Negative percentage positioning now compiles correctly, for example `-left-1/2` → `-50%`.
- Utility diagnostic paths now identify the transformed element rather than repeating its parent label.

## 0.0.0-alpha.1 - 2026-08-20

First architecture alpha of PPTX UI.

### Added

- Semantic presentation IR with a zero-dependency JSX runtime and a React element-tree adapter.
- Global semantic themes, scoped overrides, presentation-specific readable ink tokens and source-owned slide patterns.
- Static layout engine plus an optional Yoga adapter behind a public layout contract.
- Unicode-aware text measurement with shrink, truncate, clip and strict overflow policies.
- Native editable PPTX output, standalone HTML preview, manifests, diagnostics and layout snapshots.
- Portable asset normalization for SVG, WebP and AVIF with manifest provenance.
- Paint-order-aware text contrast diagnostics for known native surfaces.
- JSON-safe, revision-checked and reversible agent patch operations.
- Source registry, CLI, semantic layout diffs, verification scripts and a six-slide showcase.
- Loopback-first live preview with automatic reload and fixed artifact endpoints.
