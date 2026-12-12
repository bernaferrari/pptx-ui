# create-pptx-ui

## 0.0.0-beta.4

### Minor Changes

- 66ef283: Find components and templates by intent, plan a deck offline and read installed prop references. Add versioned CLI JSON responses, project diagnostics, opt-in agent instructions, design and accessibility review, preview contact sheets and matching MCP authoring tools. Proposed fixes are revision-checked and never applied automatically.
- 8cff47b: Add reusable layout, typography, indicator, chart and planning components and a two-slide starter. Discover complete TSX examples through `pptx-ui guide components` and MCP's `read_guide`, or list source templates with `pptx-ui add --list`.
- 6d22b75: Start from a bundled template with `pptx-ui init my-deck --template swiss` or browse with `pptx-ui init --list`. Generated projects include dev and check scripts. Preview, lint and build default to deck.tsx and build writes to dist.

### Patch Changes

- 8cff47b: Rich text: `Strong`, `Em`, `Link`, `Span`, `List` and `ListItem` export as native runs, hyperlinks and PowerPoint bullets or numbering (ADR 0029). Tailwind adds `underline`, `no-underline` and `line-through`.

  Slide patterns: `TitleSlide`, `SectionSlide`, `AgendaSlide`, `BulletsSlide`, `TwoColumnSlide`, `ImageTextSlide`, `ComparisonSlide` and `QuoteSlide`, each with content budgets.

  Async components, `React.lazy` and `Suspense` work in `toPptx`, `renderPresentation` and the CLI. New `renderReactTreeAsync` and `renderReactDeckAsync` (ADR 0031).

  `pptx-ui build` exits 1 and writes no `.pptx` when the deck has errors. `--allow-errors` writes it anyway, and `--strict` is now a no-op (ADR 0032).

  Generated IDs are scoped to the nearest explicit ancestor (`intro/text-2`), so edits elsewhere no longer renumber them.

  Breaking: `@pptx-ui/core/studio` and `pptx-ui/components/studio-starter` are removed. Studio contracts moved to the internal `pptx-ui/studio-protocol` (ADR 0030). The `pptx-ui` root no longer exports `renderReactTree` or `semanticToReactNode`; import them from `@pptx-ui/react`.

  The published packages now need Node 22.15+ instead of 24.15+ (ADR 0033).
