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
  and `<Tailwind>` tree transforms;
- deterministic output when the authored components are deterministic.

Matching standard React static rendering (like `react-email`), client-only
effects (`useEffect`, `useLayoutEffect`, `useInsertionEffect`) do not execute
during presentation evaluation. Class components, portals, HTML host elements
(`<br>`, `<div>`, etc.), and render-phase state updates fail explicitly.

## Async components

`renderReactTreeAsync()` and `renderReactDeckAsync()` also evaluate async
components, `React.lazy` and components that suspend by throwing a promise:

```tsx
async function RevenueSlide() {
  const revenue = await loadRevenue();
  return (
    <Slide id="revenue" title="Revenue">
      <Text id="revenue-total" role="title">
        {revenue.total}
      </Text>
    </Slide>
  );
}
```

Sibling async components load in parallel, and each one runs once. Nested
async components settle level by level. `<Suspense>` renders its children; the
fallback never reaches the deck, because evaluation waits for all data. A
rejected load fails the build with its original message. `toPptx()`,
`renderPresentation()`, `compilePresentation()` and the CLI use the async path,
so async components work there without extra setup. The synchronous
`renderReactTree()` rejects them with an error naming the async entry points.

The CLI uses `@pptx-ui/react/jsx-dev-runtime` to capture the source location
supplied by the TypeScript JSX transform. If your own toolchain needs file and
line provenance, use TypeScript's `react-jsxdev` transform with
`jsxImportSource` set to `@pptx-ui/react`, or pass an explicit `source` prop.
