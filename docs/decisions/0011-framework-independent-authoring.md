# ADR 0011 — Framework-independent deck authoring

Accepted on 2026-12-01.

A plain JavaScript program, a React component and an agent should be able to describe the same slide and edit one another's output. Each authoring adapter resolves its input into a semantic tree with explicit IDs. The core owns validation, revision calculation, data, patching and compilation. Layout and renderers consume the resulting document through their existing contracts.

- `@pptx-ui/core` accepts the JSON-safe tree through `createDeckSpec(tree)`. It has zero runtime dependencies. `@pptx-ui/jsx` supplies typed primitive constructors and a JSX runtime for callers who prefer those.
- `@pptx-ui/react` owns React evaluation. `@pptx-ui/node` continues to offer the React-friendly build API. A server that generates PowerPoint from data can compose core, layout, text and the PPTX renderer without installing React.
- A future Vue or Solid adapter can evaluate a snapshot of application state into that same tree. Framework reactivity, effects and DOM nodes stay on the application side of the boundary. A thin adapter earns its own package when a real authoring workflow benefits from framework-native composition.

The adapter acceptance test compares structure, data, assets and revision for equivalent input, then applies the same edit and compares the result. A packed-core consumer exercises this entry point without React installed. Host support for file I/O, fonts and PPTX generation is a separate question from the choice of authoring framework.

## Export from an application

A Node route or background job can install `@pptx-ui/export` to author with typed functions and call `renderToPptx`. This React-free package supplies the layout and text engines and returns editable PPTX bytes, diagnostics and asset conversions. The React facade adapts its input to the same function. File export and in-memory export use one package serializer. Application frameworks own their state and HTTP routes. They can send ordinary business data to a server-owned deck template.

An A2UI renderer would need a versioned catalog and rules for turning a resolved surface into static slides, including how to handle actions and unresolved bindings. Until there is a concrete catalog and consumer, agents can use the existing DeckSpec and MCP tools. [A2UI catalogs](https://a2ui.org/concepts/catalogs/)
