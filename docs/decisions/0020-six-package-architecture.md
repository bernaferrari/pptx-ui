# ADR 0020: Six-package architecture (core + framework adapters + batteries-included `pptx-ui`)

- Status: accepted
- Date: 2026-12-06

## Context

During alpha exploration the monorepo grew to 18 published npm packages,
including several single-file or plumbing packages (`@pptx-ui/export` at 141
lines, `@pptx-ui/shadcn` at 200 lines, `@pptx-ui/testing` at 263 lines,
`@pptx-ui/jsx`, `@pptx-ui/layout`, `@pptx-ui/text`, `@pptx-ui/render-pptx`,
`@pptx-ui/render-html`, `@pptx-ui/render-image`, `@pptx-ui/components`,
`@pptx-ui/tailwind`, and `@pptx-ui/registry`).

Publishing 18 separate packages creates version-skew hazards for consumers,
forces users to understand internal compiler plumbing before writing a slide,
and slows down builds and release checks. Modern TypeScript ecosystems converge
on a much smaller surface:

- **`@ui-sdk` / `@ai-sdk`** separate a zero-framework core (`@ui-sdk/core` /
  `ai`) from thin framework adapters (`@ui-sdk/react`, `@ai-sdk/react`,
  `@ai-sdk/vue`, `@ai-sdk/solid`).
- **`react-email` v6** unifies components, Tailwind, and `render()` into one
  batteries-included package (`react-email`) instead of dozens of tiny packages.

## Decision

Consolidate the 18 packages into **6 public packages** while preserving every
layer boundary from `AGENTS.md` via internal directories and explicit subpath
exports:

1. **`@pptx-ui/core`** (`packages/core`): zero external runtime dependencies,
   zero React. Owns semantic IR, `DeckSpec`, `compile`, `applyDeckPatch`,
   themes, layout snapshots, and subpath exports for `./jsx` (with
   `./jsx-runtime` and `./jsx-dev-runtime`), `./tailwind`, and `./testing`.
2. **`@pptx-ui/react`** (`packages/react`): thin React 18/19 adapter depending
   only on `@pptx-ui/core`. Owns React primitives, `<Tailwind>`, `ThemeProvider`,
   `useTheme`, `renderReactTree`, `renderReactDeck`, `semanticToReactNode`, and
   `./jsx-dev-runtime`. Future framework adapters (`@pptx-ui/vue`,
   `@pptx-ui/solid`) follow this exact package shape.
3. **`pptx-ui`** (`packages/pptx-ui`): the single batteries-included package
   for Node and browser apps. Exports React components, primitives, `Tailwind`,
   `render`, `toPptx`, `toHtml`, `toPptxResponse`, `compilePresentation`, and
   `renderHtmlDocument` on `.` (with `browser` conditional exports), plus clean
   subpaths for `./node`, `./jsx`, `./export`, `./components`, `./shadcn`,
   `./tailwind`, `./testing`, `./layout`, `./text`, `./render-pptx`,
   `./render-html`, `./studio`, `./guide`, and `./docs/*`.
4. **`@pptx-ui/cli`** (`packages/cli`): CLI, preview dev server, local Studio
   service, and `./registry` installer. Separate so `typescript` and dev-server
   dependencies never enter app bundles.
5. **`@pptx-ui/mcp`** (`packages/mcp`): MCP stdio server for AI agents,
   `./tsx-writeback`, and `./render-image` slide PNG rendering.
6. **`create-pptx-ui`** (`packages/create`): zero-dependency project
   scaffolder for `npm create pptx-ui` / `pnpm create pptx-ui`.

## Consequences

- Users install **`pptx-ui`** (plus optionally `@pptx-ui/cli` or
  `@pptx-ui/mcp`) instead of coordinating 18 scoped packages.
- `@pptx-ui/core` remains 100% dependency-free and React-free, keeping future
  Vue/Solid/plain-JS adapters trivial.
- Internal package boundaries (`core` never imports layout/renderers;
  `components` depends only on `core`/`jsx`, never renderers) remain enforced
  at module boundaries inside `packages/core` and `packages/pptx-ui`.
- Clean-consumer packaging smoke tests run against all 6 packages.
