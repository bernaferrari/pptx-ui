# 0015: One `pptx-ui` package that runs in Node and the browser

## Status

Accepted. Supersedes the `@pptx-ui/node` entry point described in earlier docs.

## Context

The main authoring package was `@pptx-ui/node`. The name told people it was for servers only, and that was true: its compiler measured text with Skia and its PowerPoint writer read images from disk. A website that wanted a download button had to wire four internal packages together (`@pptx-ui/core`, `@pptx-ui/layout/static`, `@pptx-ui/text/heuristic` and `@pptx-ui/render-pptx/browser`), and it got a simpler layout engine and estimated text widths, so its slides could differ from a Node build.

React Email solves the same problem with one package of components plus `render()`, and conditional exports that pick a Node or a browser build behind a single import.

## Decision

- **`pptx-ui` is the package people install.** It exports every primitive and component, the theme helpers, `compilePresentation()` for diagnostics and `toPptx()`, which returns the file's bytes.
- **Conditional exports pick the build.** The `browser` condition loads `dist/browser.js`; everything else loads `dist/index.js`. Both export the same names with the same types, and a test keeps them in step.
  - Node: Yoga layout and Skia text measurement. Images may be paths on disk.
  - Browser: Yoga layout and the browser's own canvas text measurement (`@pptx-ui/text/canvas`). Images must be embedded PNG or JPEG data URLs.
- **Writing files is a Node subpath.** `pptx-ui/node` exports `renderPresentation()`, which writes the `.pptx` with its preview, diagnostics and layout sidecars, and `readGuide()`.
- **Everything else is internal or an add-on.** `@pptx-ui/cli`, `@pptx-ui/create`, `@pptx-ui/shadcn`, `@pptx-ui/tailwind` and `@pptx-ui/mcp` stay separate add-ons. `@pptx-ui/core`, `layout`, `text`, the renderers and `@pptx-ui/export` remain packages for the monorepo's own boundaries, but docs point users at `pptx-ui`.

## Consequences

- `import { … } from "@pptx-ui/node"` becomes `import { … } from "pptx-ui"`. `renderPresentation` and `readGuide` move to `pptx-ui/node`.
- `renderToPptx()` is replaced in user-facing docs by `toPptx()`, which returns bytes and rejects on compile errors. `@pptx-ui/export` keeps `renderToPptx()` for callers that need the full result.
- The browser build no longer depends on Skia or `node:` modules. A browser export of a deck with an image path fails with a clear message instead of a bundler error.
- Yoga is WebAssembly, so a site with a Content Security Policy must allow `'wasm-unsafe-eval'` in `script-src`. The gallery site does.
- Text widths in the browser come from the fonts installed on that machine. Decks that must match a Node build exactly should use fonts available in both, or measure on the server.
