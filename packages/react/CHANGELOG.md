# @pptx-ui/react

## 0.0.0-beta.4

### Minor Changes

- 8cff47b: Rich text: `Strong`, `Em`, `Link`, `Span`, `List` and `ListItem` export as native runs, hyperlinks and PowerPoint bullets or numbering (ADR 0029). Tailwind adds `underline`, `no-underline` and `line-through`.

  Slide patterns: `TitleSlide`, `SectionSlide`, `AgendaSlide`, `BulletsSlide`, `TwoColumnSlide`, `ImageTextSlide`, `ComparisonSlide` and `QuoteSlide`, each with content budgets.

  Async components, `React.lazy` and `Suspense` work in `toPptx`, `renderPresentation` and the CLI. New `renderReactTreeAsync` and `renderReactDeckAsync` (ADR 0031).

  `pptx-ui build` exits 1 and writes no `.pptx` when the deck has errors. `--allow-errors` writes it anyway, and `--strict` is now a no-op (ADR 0032).

  Generated IDs are scoped to the nearest explicit ancestor (`intro/text-2`), so edits elsewhere no longer renumber them.

  Breaking: `@pptx-ui/core/studio` and `pptx-ui/components/studio-starter` are removed. Studio contracts moved to the internal `pptx-ui/studio-protocol` (ADR 0030). The `pptx-ui` root no longer exports `renderReactTree` or `semanticToReactNode`; import them from `@pptx-ui/react`.

  The published packages now need Node 22.15+ instead of 24.15+ (ADR 0033).

### Patch Changes

- 8cff47b: Per-paint alpha: `backgroundOpacity`, `borderOpacity` and `colorOpacity` (Tailwind `bg-card/80`, `text-foreground/60`, `border-*/…`, `fill-*/…`, `stroke-*/…`) export as native DrawingML alpha and feed contrast lint (ADR 0026).

  Text over an image is contrast-checked against the image's pixels in Node, browsers, the CLI and MCP; an unreadable image reports `a11y/contrast-unchecked` (ADR 0027). Remote `https:` images download only from hosts the build allows (`remoteImages`, `--allow-image-host`), refuse private addresses and redirects, and can be pinned with `<Image integrity="sha256-…">`.

  Deck source can import images (`import logo from "./logo.png"`, types from `pptx-ui/assets`); stylesheet imports fail with guidance.

  Fixes: `toPptx(<Deck/>)` and friends now type-check for React decks; a `Grid` without a set height no longer collapses to zero height in Yoga; a non-numeric `fontWeight` such as `"bold"` fails instead of exporting as regular weight; deck evaluation errors show their real cause.

- Updated dependencies [8ebda75]
- Updated dependencies [8cff47b]
- Updated dependencies [8cff47b]
- Updated dependencies [8cff47b]
  - @pptx-ui/core@0.0.0-beta.4
