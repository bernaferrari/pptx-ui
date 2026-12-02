# 0013: Themes are owned source, and defaults carry the design

## Status

Accepted.

## Context

`@pptx-ui/components` exported three finished themes (`zincTheme`, `researchTheme`, `midnightTheme`). That made a palette part of the library's API: changing one shade was a breaking change, and users who wanted a variant had to override an object they didn't own. shadcn/ui made the opposite choice, and it works: the library ships the mechanism, and the look is code you copy and edit.

The shadcn stylesheet importer lived inside `@pptx-ui/tailwind` and returned a Tailwind config. Reading a CSS palette has nothing to do with utility classes, so a deck that never used Tailwind still had to install it, and wrap the deck in `Tailwind`, to use its product's colors.

Finally, a minimal deck looked unfinished. A slide with a title and a table had no space between them, tables were set at 12 pt, and numeric columns sat left-aligned. Every example had to repeat `gap`, `fontSize` and `align` to look right. That made the README example look more complex than it should.

## Decision

- **Themes are registry items.** `zinc-theme`, `research-theme` and `midnight-theme` are source files under `examples/themes/`. `pptx-ui add zinc-theme` copies one into a project's `themes/` folder. The library keeps the mechanism: `createBrandTheme`, `defineTheme` and `extendTheme`. Gallery decks import `../../themes/zinc.ts`. After `pptx-ui add`, a gallery item sits two folders below the project's `themes/` folder, so the same import resolves.
- **`pptx-ui add` needs no flag.** A project's own `registry/registry.json` wins. Otherwise the CLI uses the registry it ships with.
- **`@pptx-ui/shadcn` is its own package.** `importShadcnTheme(css)` returns `{ theme, diagnostics }`, and the theme goes straight to `<Deck theme>`. Tailwind gains a generic `themeUtilities(theme)` that turns any theme's colors and radii into utilities. It isn't specific to shadcn.
- **Defaults do the design work.**
  - Slides get a 24 pt gap between top-level children (`theme.slide.gap`).
  - Tables default to 16 pt, resolved once at normalization so every renderer and lint agree.
  - A column without `align` right-aligns when every body cell is a number.
- **IDs are optional everywhere.** That includes `Badge`, `CardTitle` and `CardDescription`. Give one to anything an edit must find by name.

## Consequences

- Upgrading the library never repaints a deck. A theme only changes when its owner edits the file.
- `zincTheme`, `researchTheme` and `midnightTheme` are no longer exported. Run `pptx-ui add <name>-theme` and import the local file.
- `@pptx-ui/tailwind/shadcn` is gone. Use `@pptx-ui/shadcn`, plus `themeUtilities` if the deck uses Tailwind classes.
- Layouts that relied on a zero slide gap or on 12 pt tables move. Set `gap` or `fontSize` explicitly to keep the old geometry. The layout fixtures declare `gap: 0` for this reason.
