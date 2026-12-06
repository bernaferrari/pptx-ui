# PPTX UI agent contract

These rules apply to coding agents and presentation agents working in this repository.

For deck authoring, target discovery and patch examples, read the [installed agent guide](packages/pptx-ui/docs/llms.txt) or run `pptx-ui guide`.

## Non-negotiable invariants

1. The semantic deck tree is the source of truth. HTML and PPTX are render targets.
2. Public APIs must not expose PptxGenJS objects, OOXML fragments, Yoga nodes or browser DOM nodes.
3. Geometry is expressed in points. Do not introduce a second canonical unit.
4. Meaningful editable content must remain native. Rasterization is limited to declared risky or decorative assets.
5. Never silently shrink text below its declared `minFontSize`.
6. Never silently drop an unsupported feature. Emit a diagnostic, convert it under an explicit profile, or fail.
7. Every meaningful slide, region and editable text node should have a stable explicit `id`.
8. Generated files must be reproducible from source. Do not hand-edit `.pptx` artifacts.
9. Pixel WYSIWYG — treating the preview iframe, browser layout, or freeform x/y as a document — is out of scope. Experimental Studio may offer this closed verb set, each emitting a revision-checked `DeckPatch` against an explicit id, gated by `survivesCompose`, with a declared write-back class: `select`, `set-text`, `reorder`, `set-gap`, `set-padding`, `return-to-flow`, `place` (already-placed hosts only). New verbs require an ADR 0009 addendum. The kill switch is `localStorage["pptx-ui.studio.semanticCanvas"] === "0"` (default on). Flag-off is inspector-only editing plus a view-only outline (Alternative A), not a restore of implicit drag-to-place. Promotion of Studio past the experimental boundary remains gated by ROADMAP § 1.x. Withdrawal: `pnpm verify` red on compiler packages, `tests/lint-and-patch.test.mjs` + `tests/schema-contracts.test.mjs`, or the compatibility/viewer suite. Owner: Studio maintainers (`website` + `@pptx-ui/components`).
10. Do not introduce arbitrary CSS as the public layout contract.
11. A non-empty `className` must be inside `<Tailwind>` (`@pptx-ui/core/tailwind`) and must compile without ignored utilities in production.
12. Do not invent responsive, hover, dark-mode or browser-only utility variants for a fixed presentation canvas.

## Package boundaries

The workspace publishes 6 public packages (see ADR 0020): `@pptx-ui/core`, `@pptx-ui/react`, `pptx-ui`, `@pptx-ui/cli`, `@pptx-ui/mcp`, and `create-pptx-ui`. Internal module boundaries remain strict:

- `@pptx-ui/core` has zero external runtime dependencies and imports no renderer, layout, or React implementation (`./jsx`, `./tailwind`, and `./testing` depend only on core IR).
- `@pptx-ui/react` depends only on `@pptx-ui/core` (peer: React 18/19 + `react-dom`); future framework adapters (`@pptx-ui/vue`, `@pptx-ui/solid`) follow the same shape.
- Inside `pptx-ui`: `layout` consumes normalized IR and emits layout IR; `text` implements `TextMeasurer`; `render-pptx` and `render-html` consume layout IR only; `components` depends only on `@pptx-ui/core` and `@pptx-ui/core/jsx`, never on renderers.
- `tailwind` is an optional source transform (`@pptx-ui/core/tailwind`). It performs no layout and must not make CSS or Tailwind internals part of semantic IR.
- `registry` (`@pptx-ui/cli/registry`) copies source but does not evaluate it.
- `@pptx-ui/cli` orchestrates compilation and preview; it contains no layout or rendering logic of its own.

## Editing a deck

Prefer typed patch operations over rewriting a whole source file when acting as an autonomous presentation agent:

1. Read the current explicit IDs and compute the deck revision.
2. Produce a patch with a unique patch ID, actor and reason.
3. Set `baseRevision` for optimistic concurrency.
4. Apply the smallest semantic operation possible.
5. Compile and lint.
6. Render the affected slides.
7. Inspect diagnostics and visual diffs.
8. Preserve the generated inverse patch for undo.

Do not target generated normalized IDs such as `text-14`; agents should target explicit source IDs.

## Component quality

- Encode recurring layouts as source-owned slide patterns.
- Declare content budgets for titles, descriptions and repeated items.
- Prefer semantic tokens over literal colors inside reusable components.
- Use absolute positioning only for overlays, deliberate diagrams or decoration.
- Mark intentional out-of-slide decoration with `allowOutside`.
- Mark intentional overlap with `allowOverlap` at the owning region.
- Keep body text at or above the role-aware lint threshold.
- Add a real example and a regression test for every new component family.

## Utility authoring

- Prefer semantic classes such as `bg-card`, `text-primary-ink` and `border-border` over literal colors in reusable source.
- Use aliases for repeated component-level utility groups instead of copying long class strings.
- Keep utility classes static and inspectable; do not construct arbitrary class fragments that an agent cannot validate.
- Preserve the precedence contract: later classes override earlier classes, and explicit typed `style` props win last.
- Use explicit `style` for a legitimate presentation property that has no utility yet; do not approximate it with a browser-only class.
- Treat every Tailwind diagnostic as a build failure in committed presentation source.

## Compatibility

When adding an asset or renderer feature, test at least:

- native object behavior;
- portable profile behavior;
- manifest output;
- missing/unsupported input diagnostics;
- ZIP package media types for PPTX output;
- local render validity through LibreOffice in this environment.

PowerPoint, Google Slides and Keynote results must be recorded as unverified until a real viewer matrix has run.

## Required commands

```bash
pnpm bootstrap:local
pnpm verify
```

Before changing architecture, add or update an ADR in `docs/decisions`.
