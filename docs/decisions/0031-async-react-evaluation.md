# ADR 0031: Async React evaluation

- Status: accepted
- Date: 2026-12-10
- Amends: ADR 0010 (React 18 synchronous evaluator)

## Context

ADR 0010 made React evaluation one synchronous `renderToStaticMarkup` pass and
rejected async components, `React.lazy` and `Suspense`. Decks are mostly data:
a revenue slide wants to `await` its query. Authors had to hoist every fetch
above the deck and thread the results through props. react-email users expect
the opposite, because its `render()` is async.

## Decision

The evaluator keeps its synchronous pass and adds a settle loop.

- Every component boundary gets a structural path, made of its parent path,
  the child index and the key.
- In async mode, a boundary whose function returns a promise records it under
  `path|componentName` and renders nothing. So does an unloaded `React.lazy`, or
  a component that throws a promise.
- After the pass, the evaluator awaits all recorded promises in parallel and
  renders again. A boundary with a settled result replays it instead of calling
  the component again. Each pass settles one level of nesting, with a cap of 64
  passes.
- `<Suspense>` and `<SuspenseList>` render their children in both modes. Their
  fallback never reaches the deck.
- `renderReactTreeAsync` and `renderReactDeckAsync` expose the async mode.
  `compilePresentation`, `toPptx`, `renderPresentation`, the browser build and
  the CLI use it.
- The synchronous `renderReactTree` still rejects async work, now with an error
  that names the async entry points.

We did not use React's streaming renderers (`renderToReadableStream`,
`prerender`). They interleave suspended subtrees, which breaks the in-order
collection the evaluator relies on. They also do not run async function
components outside a server-components bundler.

## Consequences

- Async components run once. Sync components re-run on each pass, which is safe
  because evaluation is pure.
- `React.use(promise)` is not supported. In Fizz it suspends through an internal
  exception, not the promise, so the evaluator cannot see what to await. Use an
  async component instead.
- A component whose structural position changes between passes would lose its
  cached result. That only happens with non-deterministic rendering, which the
  evaluator already does not support.
