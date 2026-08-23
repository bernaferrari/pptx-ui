# @pptx-ui/react

React authoring for PPTX UI. The package evaluates a React element into the
same semantic deck tree used by the zero-dependency JSX runtime; HTML and PPTX
remain downstream render targets.

## Runtime contract

`renderReactTree()` and `renderReactDeck()` perform one synchronous, pure
evaluation and then dispose the in-memory root. The supported contract is:

- React `^18.3.1` with one consumer-owned React instance;
- function components, fragments, context, `memo`, and `forwardRef`;
- initial `useState` values and pure `useMemo` calculations;
- keyed children, primitive source locations, component invocation provenance,
  and `@pptx-ui/tailwind` tree transforms;
- deterministic output when the authored components are deterministic.

Effects (`useEffect`, `useLayoutEffect`, and `useInsertionEffect`), class
components, Suspense, async components, server components, portals, and state
updates during or after initial evaluation are outside this compiler contract. Unsupported
render-time features fail explicitly; effects are rejected before commit and do
not run. Fetch data before constructing the presentation and pass the result as
ordinary props.

The production evaluator uses a private in-memory host adapter based on
`react-reconciler@0.29.2`, the published reconciler paired with React 18.3. Its
objects never cross the package API. A React upgrade must update that pairing
and pass the packed-consumer compatibility fixture before the peer range is
widened.

Semantic props and children are retained by the adapter's host instances and
converted from the committed host container. The adapter does not reconstruct a
deck by walking React's committed Fiber tree. Its only read-only Fiber access is
inside host-instance creation, where the opaque host handle supplies key,
`jsxDEV` source, component-invocation provenance, and unsupported ancestor
metadata. A scoped React 18 dispatcher guard rejects effects and state updates
before commit. These two compatibility seams are private, non-exported, and
covered by the exact-version packed-consumer test.
