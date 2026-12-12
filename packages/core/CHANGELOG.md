# @pptx-ui/core

## 0.0.0-beta.4

### Minor Changes

- 8ebda75: Removed nine unused `pptx-ui` subpath exports (`./components/blocks`, `./components/target-composition`, `./tailwind`, `./testing`, `./layout/static`, `./text/heuristic`, `./text/canvas`, `./render-pptx/browser`, `./render-html/browser`). Import `pptx-ui/components`, `@pptx-ui/core/tailwind` or `@pptx-ui/core/testing` instead. Every remaining subpath now has a stability tier in `api/stability.json` (ADR 0025).

  Line-break drift no longer counts table, chart or connector label text as overflow of the text above it, compares letter-spaced text that a PDF splits per glyph, skips hidden slides and pairs slides that have reveal steps with their fully revealed page. Layout snapshots record `hidden` and `revealSteps`.

- 8cff47b: Per-paint alpha: `backgroundOpacity`, `borderOpacity` and `colorOpacity` (Tailwind `bg-card/80`, `text-foreground/60`, `border-*/…`, `fill-*/…`, `stroke-*/…`) export as native DrawingML alpha and feed contrast lint (ADR 0026).

  Text over an image is contrast-checked against the image's pixels in Node, browsers, the CLI and MCP; an unreadable image reports `a11y/contrast-unchecked` (ADR 0027). Remote `https:` images download only from hosts the build allows (`remoteImages`, `--allow-image-host`), refuse private addresses and redirects, and can be pinned with `<Image integrity="sha256-…">`.

  Deck source can import images (`import logo from "./logo.png"`, types from `pptx-ui/assets`); stylesheet imports fail with guidance.

  Fixes: `toPptx(<Deck/>)` and friends now type-check for React decks; a `Grid` without a set height no longer collapses to zero height in Yoga; a non-numeric `fontWeight` such as `"bold"` fails instead of exporting as regular weight; deck evaluation errors show their real cause.

- 8cff47b: Rich text: `Strong`, `Em`, `Link`, `Span`, `List` and `ListItem` export as native runs, hyperlinks and PowerPoint bullets or numbering (ADR 0029). Tailwind adds `underline`, `no-underline` and `line-through`.

  Slide patterns: `TitleSlide`, `SectionSlide`, `AgendaSlide`, `BulletsSlide`, `TwoColumnSlide`, `ImageTextSlide`, `ComparisonSlide` and `QuoteSlide`, each with content budgets.

  Async components, `React.lazy` and `Suspense` work in `toPptx`, `renderPresentation` and the CLI. New `renderReactTreeAsync` and `renderReactDeckAsync` (ADR 0031).

  `pptx-ui build` exits 1 and writes no `.pptx` when the deck has errors. `--allow-errors` writes it anyway, and `--strict` is now a no-op (ADR 0032).

  Generated IDs are scoped to the nearest explicit ancestor (`intro/text-2`), so edits elsewhere no longer renumber them.

  Breaking: `@pptx-ui/core/studio` and `pptx-ui/components/studio-starter` are removed. Studio contracts moved to the internal `pptx-ui/studio-protocol` (ADR 0030). The `pptx-ui` root no longer exports `renderReactTree` or `semanticToReactNode`; import them from `@pptx-ui/react`.

  The published packages now need Node 22.15+ instead of 24.15+ (ADR 0033).

- 8cff47b: `textMetrics.targets` sets text safety factors for one compatibility profile, so a deck aimed at Google Slides can reserve more room than one aimed at Keynote without changing the global margin (ADR 0028).

  `importTailwindTheme(css)` from `pptx-ui/shadcn` reads a Tailwind v4 `@theme` block (colors, fonts, type scale, weights, leading, tracking, radii, shadows, spacing and container sizes) into a preset for `<Tailwind>`. Browser-only namespaces and values PPTX cannot represent are reported in `diagnostics` instead of being dropped.

  The CLI and MCP server accept any TypeScript `^7.1.1-rc`, so the stable 7.1 release is picked up without a new PPTX UI release.
