# ADR 0019: Public React static evaluator without private internals

- Status: accepted (supersedes [ADR 0010](0010-react-18-synchronous-evaluator.md))
- Date: 2026-12-06

## Context

[ADR 0010](0010-react-18-synchronous-evaluator.md) evaluated React element trees
through a custom `react-reconciler` host paired with two React 19 private
internals:

1. Monkey-patching
   `React.__CLIENT_INTERNALS_DO_NOT_USE_OR_WARN_USERS_THEY_CANNOT_UPGRADE.H` to
   intercept hooks during evaluation.
2. Walking `react-reconciler`'s opaque internal Fiber handle (`fiber.return`,
   `fiber.elementType`, `fiber.memoizedProps`, `fiber.key`) inside
   `createInstance` to recover keys, primitive source locations, component
   invocations, and unsupported ancestors (`Suspense`, class components).

Both couplings pinned `@pptx-ui/react` to an exact React minor (`^19.3.1` with
`react-reconciler@0.34.0`), broke across React majors, and violated the goal of
standing only on React's public API surface (like `react-email`).

## Decision

`@pptx-ui/react` evaluates React element trees through React's public
`react-dom/server` (`renderToStaticMarkup`) static renderer with zero private
React internals and zero `react-reconciler` dependency:

- **No HTML serialization or DOM parsing.** Every primitive and transform node
  emits lightweight `null`-returning collector components (`EnterNode`,
  `EmitText`, `ExitNode`) inside `renderToStaticMarkup`, so `renderToStaticMarkup`
  produces `""` while building the semantic `RawElement` tree directly in memory.
- **Native React hooks and context.** User function components, `memo`, and
  `forwardRef` execute inside a thin boundary component rendered by
  `renderToStaticMarkup`. React's own public server dispatcher powers
  `useContext`, React 19 `<Context value={...}>`, `<Context.Provider>`,
  `<Context.Consumer>`, `React.use(Context)`, initial `useState`/`useReducer`,
  `useMemo`, `useCallback`, `useRef`, and `useId`.
- **Public provenance and keys.** `key`, explicit `source` / `jsx-dev-runtime`
  locations, and nearest component invocation sites are tracked directly from
  public React element fields as each component's returned element tree is
  wrapped — without inspecting Fiber internals.
- **Explicit rejection of unsupported constructs.** `Suspense`, `React.lazy`,
  class components (before constructor or lifecycle methods execute), portals,
  `async` components, HTML host elements (`<br>`, `<div>`, etc.), and
  render-phase state updates fail explicitly with actionable errors.
- **Standard React static-rendering semantics for effects.** Matching
  `react-dom/server` and `react-email`, client-only effects (`useEffect`,
  `useLayoutEffect`, `useInsertionEffect`) do not run during static presentation
  evaluation. Shared React UI components that contain harmless effects can be
  reused safely without monkey-patching React internals.
- **Wide peer compatibility.** `@pptx-ui/react` and `pptx-ui` declare peer
  dependencies on `"react": "^18.0.0 || ^19.0.0"` and
  `"react-dom": "^18.0.0 || ^19.0.0"`, working in Node, browsers (via
  `react-dom/server.browser`), Bun, Deno, and Edge runtimes.

## Consequences

- Zero usage of React private internals (`__CLIENT_INTERNALS_*`, Fiber handles)
  and zero dependency on `react-reconciler`.
- Compatible with both React 18 and React 19 (and future React releases that
  preserve `react-dom/server`'s `renderToStaticMarkup`).
- Consumers of `@pptx-ui/react` / `pptx-ui` provide `react` and `react-dom`
  (matching standard React ecosystem packages such as `react-email`).
- Plain-JavaScript / zero-React consumers using `@pptx-ui/core`, `@pptx-ui/jsx`,
  or `@pptx-ui/export` remain completely React-free.
