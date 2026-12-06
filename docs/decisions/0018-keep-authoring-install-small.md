# Keep authoring dependencies at their point of use

The public React authoring entry remains `pptx-ui`. Its React components
adapt the source-owned components without making the semantic component
package load the React runtime. React Tailwind uses `@pptx-ui/tailwind/react`
and creates real React elements through React's public API. The layout snapshot is a
serialization of the compiler's layout model and belongs in core. The testing
package re-exports its existing snapshot API.

Experimental TSX write-back lives in the MCP add-on. The Studio CLI imports the
same implementation. CLI and MCP declare the TypeScript compiler dependency.
MCP checks syntax and reads source spans in a scoped compiler session that
ends after each batch of patch analyses. Native image conversion and Skia are
optional dependencies that remain part of a default Node install. Browser-only
consumers can omit optional dependencies when installing the authoring package.
