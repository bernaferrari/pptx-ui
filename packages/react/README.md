# @pptx-ui/react

React authoring for PPTX UI. The package evaluates a React element into the
same semantic deck tree used by the zero-dependency JSX runtime; HTML and PPTX
remain downstream render targets.

## Runtime contract

`renderReactTree()` and `renderReactDeck()` perform one synchronous, pure
evaluation using React's public `react-dom/server` (`renderToStaticMarkup`) API
— with zero React private internals and no `react-reconciler` dependency. The
supported contract is:

- React 18 or React 19 (`^18.0.0 || ^19.0.0`) with matching `react-dom`;
- function components, fragments, `StrictMode`, `Profiler`, `memo`, and
  `forwardRef`;
- `Context.Provider`, React 19 `<Context value={...}>`, `Context.Consumer`,
  `useContext`, and `React.use(Context)`;
- initial `useState` / `useReducer` values, `useMemo`, `useCallback`, `useRef`,
  and `useId`;
- keyed children, primitive source locations, component invocation provenance,
  and `@pptx-ui/tailwind` tree transforms;
- deterministic output when the authored components are deterministic.

Matching standard React static rendering (like `react-email`), client-only
effects (`useEffect`, `useLayoutEffect`, `useInsertionEffect`) do not execute
during presentation evaluation. Class components, `Suspense`, `React.lazy`,
async components, portals, HTML host elements (`<br>`, `<div>`, etc.), and
render-phase state updates fail explicitly. Fetch data before constructing the
presentation and pass the result as ordinary props.

The CLI uses `@pptx-ui/react/jsx-dev-runtime` to capture the source location
supplied by the TypeScript JSX transform. If your own toolchain needs file and
line provenance, use TypeScript's `react-jsxdev` transform with
`jsxImportSource` set to `@pptx-ui/react`, or pass an explicit `source` prop.
