# Architecture

## Goal

PPTX UI should become the dependable authoring and verification layer for presentations: ergonomic enough for product engineers, constrained enough to preserve design quality, and structured enough for autonomous agents.

The central design rule is separation:

```text
JSX / React adapter
        ↓
Raw semantic tree
        ↓ optional source transforms (`<Tailwind>`, `@pptx-ui/core/tailwind`)
Style-resolved semantic tree
        ↓ normalize themes, ids, roles
Normalized semantic IR
        ↓ layout + text measurement
Layout IR with fixed frames
        ↓ lint / inspect / render
PPTX · HTML · manifest · diagnostics
```

No renderer owns authoring semantics. No component talks directly to PowerPoint internals.

## Core invariants

### Semantic IR, not HTML

A presentation is not modeled as a webpage. The semantic tree contains presentation-specific primitives and roles:

- deck, slide and notes;
- boxes and layout regions;
- text with typography roles and overflow policy;
- native shapes and lines;
- images with declared fit and export policy;
- themes and scoped overrides.

HTML is useful for local inspection, but it is only one renderer. This prevents browser-only behavior from becoming an accidental compatibility promise.

### Fixed canvas, compile-time adaptation

Slides have fixed dimensions. “Responsiveness” means choosing or composing a valid layout at compile time based on content—not reflowing at presentation time.

A component can enforce:

- maximum title length;
- supported item counts;
- minimum font size;
- maximum lines;
- overflow behavior;
- alternate slide patterns.

The compiler never treats microscopic text as a successful layout.

### Target-composition contract

Studio target selection is a pure compilation derivation owned by
`pptx-ui/components`. The canonical browser document remains one `DeckSpec`;
switching among `wide` (960 × 540 pt), `standard` (720 × 540 pt), and `portrait`
(540 × 960 pt) returns a revision-checked `DeckPatch` and a separate compiled
document. That derived patch is disposable compile state and never enters the
author's undo history.

Studio canvas verbs are documented in
[ADR 0009](decisions/0009-semantic-direct-manipulation.md): the overlay
manipulates compiler HTML; DeckSpec remains the document.

Studio-compatible patterns publish versioned metadata, supported targets,
content budgets, and stable IDs for every editable leaf. Content-owned IDs are
identical across targets. Target-only structural wrappers end in
`--layout-wide`, `--layout-standard`, or `--layout-portrait` so callers cannot
mistake them for durable content identity. Pattern adapters change structure and
style deliberately; they do not scale a wide slide, rewrite text/data, drop
content, or shrink below component minimums. A versioned pattern without a
registered adapter produces `UNSUPPORTED_TARGET_PATTERN` instead of a
best-effort stretch.

### Points are canonical

All public geometry and layout IR use points. Conversion to PowerPoint inches happens only in the PPTX renderer:

```text
72 points = 1 inch
960 × 540 points = 13.333… × 7.5 inches
```

Keeping one canonical unit avoids browser-pixel and PowerPoint-inch drift.

## Package graph

```text
                  ┌──────────────────────────────────────────┐
                  │ @pptx-ui/core                            │
                  │ IR · compiler · ./jsx · ./tailwind · ./testing │
                  └────────────────────┬─────────────────────┘
                                       │
                  ┌────────────────────┴─────────────────────┐
                  │                                          │
          ┌───────▼────────┐                       ┌─────────▼──────────┐
          │ @pptx-ui/react │                       │ pptx-ui            │
          │ React 18/19    │──────────────────────►│ layout · text ·    │
          │ adapter        │                       │ components · shadcn│
          └────────────────┘                       │ PPTX & HTML render │
                                                   └─────────┬──────────┘
                                                             │
                                            ┌────────────────┼────────────────┐
                                            │                │                │
                                    ┌───────▼──────┐ ┌───────▼──────┐ ┌──────▼─────────┐
                                    │ @pptx-ui/cli │ │ @pptx-ui/mcp │ │ create-pptx-ui │
                                    │ preview ·    │ │ MCP server · │ │ project        │
                                    │ studio ·     │ │ slide images │ │ scaffolder     │
                                    │ registry     │ └──────────────┘ └────────────────┘
                                    └──────────────┘
```

Six public packages ([ADR 0020](decisions/0020-six-package-architecture.md)). `@pptx-ui/cli` orchestrates the graph and distributes source-owned registry patterns without becoming a runtime dependency. `<Tailwind>` (`@pptx-ui/core/tailwind`) is an optional authoring transform: the core compiler and renderers do not depend on it.

The CLI preview server builds each generation in a separate temporary directory
and swaps the served artifacts after a successful render. It watches the entry
module and the files it imports, including during recovery from a parse error.

The source loader transpiles `.ts`, `.tsx`, and `.jsx` decks. It walks static
imports and re-exports, preserves distinct source filenames in its temporary
ES modules, and resolves package imports relative to the importing file.
Projects can also supply JavaScript produced by their own build tools.
Primitive source locations flow through normalization, layout, and diagnostics.
Files outside the project root appear by basename in portable sidecars.

## Studio boundary

Studio is an experimental compiler client. Its browser state is a `DeckSpec`, and
every edit is a revision-checked `DeckPatch`; it does not own a second layout
engine or a filesystem capability. The loopback-first Studio service accepts a
validated browser-safe request and returns fixed, run-scoped artifact URLs.

The synchronous HTTP contract is backed by a bounded FIFO scheduler. Pending
work has a capacity and queue-wait deadline; a newer pending revision replaces
the older revision for the same document. Each render runs in a worker thread so
the request deadline and service shutdown can terminate computation, remove
partial output, and release the queue. Studio explicitly selects the static
layout engine and heuristic measurer inside that worker; this is a deliberate
service choice, not Yoga-unavailability fallback.

| Owner                | Responsibility                                                                       |
| -------------------- | ------------------------------------------------------------------------------------ |
| `@pptx-ui/core`      | Documents, patches, request validation, and the Studio protocol.                     |
| `pptx-ui/components` | Addressable patterns, content budgets, and target composers.                         |
| `pptx-ui`            | Render-to-run-directory facade over compilation and artifacts.                       |
| `@pptx-ui/cli`       | HTTP, authorization, scheduling, temporary-run lifecycle, and fixed artifact routes. |
| `website`            | Interaction state, patch authoring, and display of compiler artifacts.               |

`@pptx-ui/cli` may depend on `pptx-ui`. The website may depend only on
`@pptx-ui/core` and browser UI libraries: it must not import `pptx-ui`,
the CLI, renderer packages, `node:*` modules, or direct filesystem APIs.

## Authoring layers

### Zero-dependency JSX runtime

`@pptx-ui/core/jsx` implements the automatic JSX runtime for presentation elements. It evaluates pure function components directly and emits frozen `RawElement` values.

Benefits:

- no React dependency for code-generated decks;
- deterministic plain data before compilation;
- easy use from scripts and agents;
- familiar JSX ergonomics.

### React adapter

`@pptx-ui/react` converts a React element tree into the semantic tree using
React's public `react-dom/server` (`renderToStaticMarkup`) static renderer with
zero private React internals and no `react-reconciler` dependency. It supports
React 18 and React 19 (`^18.0.0 || ^19.0.0`) with matching `react-dom`: host
primitives, fragments, pure function components, `memo`, `forwardRef`, context
(`Context.Provider`, React 19 `<Context value={...}>`, `Context.Consumer`,
`useContext`, `React.use`), initial `useState`/`useReducer`, `useMemo`,
`useCallback`, `useRef`, and `useId`. Matching `react-dom/server` and
`react-email`, client effects do not execute during static evaluation. Class
components, portals, HTML host elements and render-phase state updates fail
explicitly. Async components, `React.lazy` and `Suspense` work through the async
path (`renderReactTreeAsync`, used by `toPptx` and the CLI): it renders, awaits
every pending component in parallel and renders again until the tree settles.
Plain element-like objects use the lightweight expansion path and cannot run
hooks or context. See [ADR 0019](decisions/0019-public-react-static-evaluator.md)
and [ADR 0031](decisions/0031-async-react-evaluation.md).

### Optional source transforms

The authoring tree supports narrowly scoped transforms that run after user components are expanded but before normalization. `<Tailwind>` (`@pptx-ui/core/tailwind`, re-exported from `pptx-ui` and `@pptx-ui/react`) uses this boundary to compile static utility classes into typed PPTX UI props.

The transform boundary is deliberately generic and internal:

- adapters receive an immutable expanded subtree;
- adapters return ordinary `RawElement` values;
- adapters may not perform layout or inspect renderer internals;
- all output must still satisfy the semantic primitive contracts;
- normalization rejects unresolved `className` values.

This keeps Tailwind optional and prevents it from becoming part of the core IR. It also leaves room for future design-token, localization or compile-time policy transforms without creating a plugin system that can mutate arbitrary compiler state. See [`TAILWIND.md`](TAILWIND.md) and [ADR 0006](decisions/0006-tailwind-is-a-safe-utility-adapter.md).

## Normalization

Normalization is responsible for:

- validating the root and slide structure;
- flattening children;
- cascading themes;
- resolving text roles into typography defaults;
- resolving slide size and background;
- assigning deterministic generated IDs;
- rejecting duplicate explicit IDs;
- extracting notes;
- rejecting unresolved authoring-only props such as `className`.

Generated IDs are useful for manifests and diagnostics. Agent patches should address explicit source IDs because generated IDs can change when siblings are inserted.

## Layout

### Why Yoga

Yoga is a strong fit for the production flexbox subset:

- row and column layout;
- grow, shrink and basis;
- alignment and justification;
- padding, margin and gaps;
- min/max constraints;
- absolute positioning;
- external measurement callbacks.

PPTX UI wraps Yoga behind the `LayoutEngine` interface. The public API is a typed presentation subset, not Yoga's API.

Configuration rules:

- use a dedicated Yoga `Config` per layout run;
- disable point-scale rounding with `pointScaleFactor = 0`;
- use web defaults when available;
- create every node with the same config;
- free the full tree and config after extraction;
- measure text through the selected `TextMeasurer`;
- keep Yoga values in points.

Yoga is a layout dependency, not the authoring contract. PPTX UI owns style
normalization, intrinsic media sizing, text shaping/measurement, semantic grid
composition and all overflow policy. That boundary keeps the public API stable if
profiling later justifies a Rust/Wasm implementation.

The Node facade and CLI select Yoga by default. `"static"` is an explicit
selection, and Yoga loading failure is reported instead of silently changing
engines. This makes engine choice reproducible across machines.

### Why not CSS Grid inside Yoga

Yoga is a flexbox engine. Emulating CSS Grid would create a partial browser contract with surprising edge cases. `<Grid>` is instead a semantic component that expands to deterministic nested rows and equal-width cells. More advanced presentation grids should be implemented as explicit components or future layout strategies.

### Explicit static engine

`StaticLayoutEngine` provides a dependency-free deterministic implementation of the supported flex subset. It exists for:

- unit tests;
- explicitly selected offline compilation;
- debugging and differential comparison;
- terminating services such as Studio, which explicitly select it inside the
  render worker.

It is not claimed to be a full Flexbox implementation. The real-Yoga fixture
suite compares both engines on the supported subset and separately requires
complete non-geometric `LayoutNode` parity. Geometry outside that subset is not
an equivalence claim. See [ADR 0002](decisions/0002-yoga-behind-layout-interface.md)
and `tests/yoga-flex.test.mjs`.

## Text measurement

Text is the hardest interoperability boundary. Layout depends on measured text, while PowerPoint and Google Slides may use different font metrics.

The `TextMeasurer` contract accepts:

- text;
- width and height constraints;
- typography metrics;
- maximum lines;
- overflow policy;
- horizontal and vertical safety factors.

The compiler includes the following features.

- `SkiaTextMeasurer` for real local font measurement;
- `HeuristicTextMeasurer` for dependency-light deterministic tests;
- Unicode grapheme-aware token breaking;
- binary font-size search for `shrink`;
- ellipsis for `truncate`;
- explicit overflow reporting for `error`.

Theme-level safety factors intentionally reserve additional room for viewer-specific differences.

## Layout IR

After layout, every node has a fixed frame and resolved visuals. Renderers receive no flex instructions and perform no layout.

A layout text node includes:

- source text and rendered lines;
- resolved font family, size, weight and line height;
- natural measured dimensions;
- overflow and truncation flags;
- stable semantic ID.

This makes the layout result inspectable, serializable and usable by agents.

## PPTX renderer

The PPTX renderer uses native PowerPoint objects whenever practical:

- text boxes;
- shapes;
- lines;
- images;
- slide notes;
- document metadata.

Stable semantic IDs become PowerPoint object names. The renderer also produces a manifest containing slide IDs, node IDs, roles, frames and converted assets.

The renderer is deliberately behind a narrow local adapter so PptxGenJS types and implementation details do not leak into the public packages.

## Renderer conformance

Both renderers consume `LayoutDeck`. The machine-readable
[`renderer-conformance.v1.json`](../packages/pptx-ui/docs/renderer-conformance.v1.json) classifies every
public visual property as `exact-layout`, `preview-equivalent`,
`native-approximate`, or `unsupported`. Exact layout covers shared resolved
frames and compiler-selected text lines; it does not assert pixel identity.
Editable native tables, charts, viewer typography, shadows, corner geometry,
and image fitting remain approximate in the HTML proof. New visual properties
must be classified and covered by `tests/renderer-conformance.test.mjs`.

An explicit owned-export mode post-processes the generated OPC package through
public JSZip/XML APIs and adds a namespaced custom XML item containing canonical,
SHA-256-verified DeckSpec bytes. Studio enables this mode with the canonical
source document and selected target; the target-derived compile document still
owns the native rendered objects. The reader accepts bounded bytes, validates ZIP
safety, package registration, envelope version/hash, DeckSpec graph, and semantic
revision, and returns `owned`, `no-source`, or `invalid`. It never infers semantic
source from arbitrary native OOXML objects.

## Foreign template bridge

The foreign-PPTX path is a separate preservation adapter, not another DeckSpec
reader. Browser-safe `TemplateSpec` exposes only slide size, normalized
theme/font metadata, synthetic master/layout identities, placeholder names/types,
point bounds, content compatibility, and diagnostics. Foreign bytes and
`@office-kit/pptx` handles stay inside `pptx-ui` and the authenticated
loopback service.

Version 1 requires an explicit, hash/revision-bound mapping from DeckSpec node IDs
to named template placeholder IDs. It adds a slide through the selected layout,
sets only supported text or embedded-image content, and writes a new artifact.
The original upload remains byte-identical and downloadable for the bounded
template session. A part-hash preservation report lists changed, added, removed,
and byte-identical parts; an unexplained change to an original part refuses the
export.

The exact-pinned adapter is an optional dependency. Without it, users keep the
compiler and owned round-trip APIs and receive `TEMPLATE_RUNTIME_UNAVAILABLE`
for this feature.
Unknown objects remain opaque package parts. They are never rendered as if they
were editable semantic content and never enter the canonical DeckSpec tree.

## Asset policy

Each image declares an export policy:

- `native`: preserve a supported source format;
- `safe-raster`: normalize risky formats when the compatibility profile requires it.

Under safe profiles, SVG, WebP and AVIF are converted to PNG. Conversion is explicit in the manifest. The system does not rasterize semantic text or layout regions merely to make a screenshot look correct.

## Diagnostics

The linter currently checks:

- negative dimensions;
- nodes outside slide bounds;
- parent-child overflow;
- text overflow;
- role-aware small text;
- text contrast against native paint order, including known alpha-composited
  sibling surfaces;
- image alternative text;
- suspicious top-level overlap.

Intentional exceptions are local and explicit:

- `allowOutside` for decorative bleed;
- `allowOverlap` for deliberate overlays.

Contrast evaluation deliberately declines to guess when text is over unknown image
pixels. Future checks should include alignment rhythm, orphaned labels, density,
reading order, font availability and viewer-specific visual diffs.

## Agent patch protocol

Agents should modify semantics, not coordinates. `DeckPatch` provides:

- schema versioning;
- unique patch ID;
- actor and reason;
- optimistic `baseRevision`;
- typed operations;
- immutable application;
- audit entries;
- automatically generated inverse patch.

The compiler supports the following features.

- `set-text`;
- `set-props`;
- `replace-node` while preserving ID;
- `remove-node` with an addressable parent;
- `insert-child` with an explicit inserted ID.

Replacement and insertion payloads use a JSON-safe serialized element shape. A
patch, its generated inverse and its audit entries therefore survive a JSON round
trip instead of depending on in-memory JSX symbols. Manifests and layout snapshots
carry the same `sourceRevision` so agent systems can connect a proposal to the
exact compiled artifacts they reviewed.

A pure deterministic FNV-1a revision is used for conflict detection. It is not a cryptographic signature. Signed automation should sign the patch envelope separately.

## Registry

The source registry is a separate concern from runtime components. An item declares:

- source files;
- target paths;
- package dependencies;
- registry dependencies;
- type and metadata;
- optional content budgets and compatibility information.

Installation is dependency-first, refuses accidental overwrites, validates paths and copies source into the consumer repository.

## Performance strategy

The first optimization target is deterministic correctness, but the architecture avoids obvious bottlenecks:

- immutable semantic trees are cheap to cache by revision;
- normalization and linting are linear in node count;
- text measurement can be cached by text/style/constraint key;
- slide layout can be parallelized because slides are independent;
- asset conversion can be cached by content hash and target profile;
- renderers consume fixed frames and do no recursive measurement.

A Rust/Wasm layout and text core remains an option after profiling. It should implement the existing interfaces rather than force a rewrite of the authoring API.

## Release gates

A public `0.1` should not be called production-ready until it has:

1. PowerPoint Windows and macOS rendering fixtures;
2. Google Slides desktop and Android import fixtures;
3. Keynote and LibreOffice release smoke tests;
4. font-availability diagnostics;
5. grouped diagrams with native editability;
6. a published registry and install flow;
7. visual regression snapshots;
8. benchmark decks with density and multilingual text;
9. reproducible package publishing and provenance.
