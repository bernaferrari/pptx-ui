# @pptx-ui/react

React authoring for PPTX UI. The package evaluates a React element into the
same semantic deck tree used by the zero-dependency JSX runtime; HTML and PPTX
remain downstream render targets.

## Runtime contract

`renderReactTree()` and `renderReactDeck()` perform one synchronous, pure
evaluation and then dispose the in-memory root. The supported contract is:

- React `^19.3.1` with one consumer-owned React instance;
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
`react-reconciler@0.34.0`, the published reconciler paired with React 19.3. Its
objects never cross the package API. A React upgrade must update that pairing
and pass the packed-consumer compatibility fixture before the peer range is
widened.

The adapter reads semantic props and children from its committed host container.
During host-instance creation it reads the key, component invocation and
ancestor metadata. The CLI uses `@pptx-ui/react/jsx-dev-runtime` to capture the
source location supplied by the TypeScript JSX transform. If your own toolchain
needs file and line provenance, use TypeScript's `react-jsxdev` transform with
`jsxImportSource` set to `@pptx-ui/react`, or pass an explicit `source` prop.

A scoped React 19 dispatcher guard rejects effects and state updates before
commit. The packed-consumer test exercises the evaluator with the supported
React and reconciler versions.
