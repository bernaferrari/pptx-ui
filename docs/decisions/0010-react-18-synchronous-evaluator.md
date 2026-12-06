# ADR 0010: React 18 synchronous evaluator

- Status: superseded by [ADR 0019](0019-public-react-static-evaluator.md)
- Date: 2026-08-23

Superseded: `@pptx-ui/react` no longer uses `react-reconciler` or React 19
private internals. See [ADR 0019](0019-public-react-static-evaluator.md) for the
current `react-dom/server` static evaluator.

## Context

Calling function components directly cannot support React hooks or context and
produces invalid-hook failures. `react-test-renderer` is deprecated and is not a
production runtime contract. PPTX UI still needs React-authored decks to resolve
to the same JSON-safe semantic tree as the zero-dependency JSX runtime.

## Decision

`@pptx-ui/react` uses a private, synchronous, in-memory host renderer built on
`react-reconciler`. The package contract is React `^18.3.1` with reconciler
`0.29.2`; the exact compatibility pair is tested and must move together.

The evaluator supports pure function components, fragments, memo, forwardRef,
context, `useContext`, render-time `useState`, and `useMemo`. It requires a
synchronous commit. Effects, class components, Suspense, and asynchronous
components fail explicitly. The host tree is never exposed as a public API and
is disposed after every evaluation.

Plain element-like objects retain the lightweight expansion path. They are not
real React elements and therefore cannot run hooks or context.

## Consequences

- React-authored decks can use the documented synchronous hooks and context
  while producing the same semantic `RawElement`/DeckSpec model.
- The original alpha supported React 18.3. Expanding the peer range requires a matched
  reconciler, evaluator fixtures, clean-consumer packaging evidence, and an
  update to this ADR.
- Effects and async data loading stay outside presentation evaluation. Authors
  resolve I/O before calling `renderReactTree`.
- `tests/react-authoring.test.mjs` is the executable capability contract.

## React 19 migration

The active pairing is React 19.3 with reconciler 0.34. The host uses synchronous updates and explicitly flushes each commit. The CLI captures authored TSX locations at the JSX runtime boundary because React 19 discards the old source argument. The dispatcher guard still runs only during deck evaluation.

The reconciler's opaque host handle is read only in the metadata adapter. A React
upgrade must preserve the component invocation, primitive source location and
key through the public TSX loader. The host tree and its child order come from
the reconciler's committed output.
