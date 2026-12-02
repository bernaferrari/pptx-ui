# Changelog

## Unreleased

### Changed

- Themes are source you own, like shadcn/ui. `zincTheme`, `researchTheme` and `midnightTheme` are no longer exported. Run `pptx-ui add zinc-theme` (or `research-theme`, `midnight-theme`) to copy one into `themes/`. `pptx-ui add` now finds its registry without a flag. See ADR 0013.
- The shadcn stylesheet importer moved from `@pptx-ui/tailwind/shadcn` to its own package, `@pptx-ui/shadcn`, and returns a theme for `<Deck theme>`. Tailwind decks expose any theme's colors and radii with `themeUtilities(theme)`.
- Better defaults: slides space their children 24 pt apart (`theme.slide.gap`), tables default to 16 pt, numeric columns right-align unless `align` is set, and `Badge`, `CardTitle` and `CardDescription` no longer require an `id`.
- Requires Node.js 24.15 or newer and pnpm 12.

### Added

- Connectors are easier to read and more flexible. Arrowheads default to PowerPoint's large size, lines stop 4 pt short of each node (`gap`, or `from.gap` / `to.gap`), and a `center` endpoint attaches on the side facing the other node. New options: `routing="curved"`, rounded elbow bends (`radius`), `arrowSize` (`sm`, `md`, `lg`) and the `stealth`, `arrow` and `diamond` heads. Each routed connector exports as one native shape rather than one line per segment, and the HTML and PNG previews draw the same path and heads from shared geometry. Strokes follow Figma's line ends: round caps and joins, an open chevron by default (`endArrow="arrow"`), heads that scale with `width` (default 2 pt), dashes and round dots tuned for round caps, and filled heads with softened corners in the previews. Pass `endArrow="none"` for a plain line. Connectors that share a side of a node get their own ports instead of overlapping, and `Flowchart` fans a branching decision out from its top and bottom vertices.
- `Flowchart` lays out a process diagram with dagre and draws it as native shapes and connectors. Labelled edges get room only in the ranks they cross.

- Named typography roles now work in TypeScript and inherit the scoped body style. Roles support italics, case and balanced line breaks (`textWrap: "balance"` or `text-balance`). Read the installed example with `pptx-ui guide typography`.

- `renderToPptx(deck)` returns editable PowerPoint bytes and their media type for downloads. Use `@pptx-ui/export` on a Node server with any frontend, or `@pptx-ui/node` to author the same download in React.

- `@pptx-ui/create` scaffold with a `pptx-ui init` command that detects whether it runs inside this workspace (`workspace:*` versions) or standalone (`^0.0.0-alpha.3` plus an honest note that the packages are not yet published to npm).
- Multi-file TSX loading for `pptx-ui preview` and friends: relative imports are bundled with cycle detection, and bare specifiers resolve through `import.meta.resolve`. The previous single-file limitation is gone.
- Incremental compile cache: an unchanged rebuild performs zero retranspiles.
- Five new primitives: `Group`, `Connector` (straight and elbow variants with labels), slide masters/placeholders, table pagination (`rowsPerPage`, split policy, continued headers), and richer charts (area, doughnut and scatter kinds plus stacked series and extra-small sizing).
- Preview workbench: slide pager with keyboard navigation, artifact bar with `.pptx` download and diagnostics pill plus an honesty note about preview fidelity, SSE built events that carry compile time in milliseconds, structured `file:line` error overlays, and first-run failures that serve a structured page instead of a stack trace.
- Viewer-matrix harness: Keynote on macOS 14.5 verified with PDF-export hashes recorded in `artifacts/viewers/report.json`; PowerPoint and LibreOffice remain honestly unverified on this host.
- Example gallery (`examples/gallery`, five decks / ten slides / zero diagnostics) with a website gallery section — per-slide snapshots, source toggles and `.pptx` downloads — plus three new registry items: `quote-layout`, `connector-flow` and `data-table-chart`.
- GitHub Actions workflows for the verification gate and the viewer matrix (`.github/workflows/verify.yml`, `.github/workflows/viewer-matrix.yml`).

### Changed

- README and the local website now lead with compose → preview the compiled artifact. Studio is documented as an optional compiler client.
- `pptx-ui preview <deck.tsx>` loads multi-file TypeScript decks; the earlier single-file-only restriction no longer applies.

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
