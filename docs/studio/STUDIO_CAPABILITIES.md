# Studio capability and round-trip matrix

PPTX UI is a source-owned presentation compiler with a local visual Studio. Its
strongest path is semantic React/TSX or DeckSpec in and native, editable
PowerPoint out. “Responsive” means recompiling the same semantic content for an
explicit target—not stretching a finished slide and not reverse-engineering
arbitrary PowerPoint coordinates.

## Source and round-trip tiers

| Source tier            | Open or import                                                                | Visual editing                                                                 | Preview                                                        | Delivery                                                                                         | Return path                                                                                        | Current boundary                                                                                                                                                                                                                                                     |
| ---------------------- | ----------------------------------------------------------------------------- | ------------------------------------------------------------------------------ | -------------------------------------------------------------- | ------------------------------------------------------------------------------------------------ | -------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| React/TSX              | Compile through the Node API or CLI                                           | Edit the resulting DeckSpec in Studio                                          | HTML, layout, manifest, and diagnostics                        | Native editable PPTX plus proof artifacts                                                        | Generate primitive TSX for any DeckSpec; apply a previewed patch only to supported mapped literals | Direct single-file TSX carries portable source locations. Multi-file graphs need an external bundler. In-place write-back supports direct primitive literals and the registered `MetricGridSlide` adapter; expressions and arbitrary component internals are refused |
| DeckSpec JSON          | Lossless validated import                                                     | Full supported semantic editing, undo/redo, local drafts, and target switching | Same compiler-backed proof as TSX                              | Native editable PPTX plus DeckSpec and proof bundle                                              | Lossless DeckSpec export/import                                                                    | Schema v1 only; malformed or over-limit documents are refused before replacing the current draft                                                                                                                                                                     |
| PPTX UI-owned PPTX     | Recover the embedded, hashed DeckSpec when its source envelope remains intact | Same as DeckSpec after recovery                                                | Recompiled from recovered source                               | A new native PPTX and proof bundle                                                               | Lossless for unchanged PPTX UI-owned files whose envelope validates                                | Some third-party viewers, including the tested LibreOfficeDev build, strip custom XML on save; keep DeckSpec JSON as the durable escape hatch                                                                                                                        |
| Foreign PPTX template  | Inspect bounded theme, font, master, layout, and placeholder metadata         | Map current text or embedded images to supported placeholders                  | Schematic mapping preview and preservation diagnostics         | A new copy with a bound slide; original remains unchanged and downloadable for the local session | Re-open as a template bridge input; this is not DeckSpec reconstruction                            | Requires optional `@office-kit/pptx` 0.30.0; SmartArt, animations, charts, OLE, media, and unknown extensions stay opaque                                                                                                                                            |
| Arbitrary foreign PPTX | Classified as foreign/no owned source                                         | Not reconstructed into semantic nodes                                          | Original can be retained by the bounded template workflow only | No claim of arbitrary object editing or lossless semantic round trip                             | None                                                                                               | Use the explicit template-placeholder bridge or rebuild the content as source-owned components                                                                                                                                                                       |

## Delivery targets

| Target or artifact | Current support                                                                             | Evidence and limitation                                                                                                                                   |
| ------------------ | ------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Wide               | 960 × 540 semantic points (16:9)                                                            | Canonical Metric Grid composition and deterministic layout tests                                                                                          |
| Standard           | 720 × 540 semantic points (4:3)                                                             | Target-specific two-column composition; stable content IDs survive recomposition                                                                          |
| Portrait           | 540 × 960 semantic points                                                                   | Target-specific rows, content budgets, and text limits; not a scaled wide slide                                                                           |
| PowerPoint `.pptx` | Native text boxes, shapes, lines, tables, charts, images, notes, and named semantic objects | Editable output; structural and LibreOffice headless checks run locally. Proprietary PowerPoint automation is not yet part of CI                          |
| HTML preview       | Standalone compiler artifact shown in a constrained Studio iframe                           | Exact resolved frames and compiler-selected lines; visual paint follows the renderer conformance classification and is not an independent source of truth |
| Google Slides      | Import the emitted PPTX using a conservative compatibility profile                          | SVG, WebP, and AVIF are normalized when required; no automated proprietary Google Slides viewer matrix yet                                                |
| Apple Keynote      | Open/import the emitted PPTX                                                                | No automated Keynote viewer matrix yet; viewer-specific line wrapping remains possible                                                                    |
| Proof bundle       | HTML, manifest, diagnostics, layout, DeckSpec, and PPTX                                     | Every downloadable artifact is tied to the same compile run and source revision                                                                           |

The [renderer conformance matrix](../../packages/pptx-ui/docs/renderer-conformance.v1.json) distinguishes
`exact-layout`, `preview-equivalent`, `native-approximate`, and `unsupported`.
Exact means both renderers consume the same resolved compiler value; it does not
mean proprietary viewers produce identical pixels. See [viewer results](../VIEWER_VALIDATION.md) for the observed Keynote and Google Slides behavior and the outstanding PowerPoint check.

## Supported authoring surface

The low-level JSX surface includes decks, slides, rows, columns, grids, boxes,
text, shapes, lines, images, notes, native tables, and native charts. Source-owned
components currently include Hero, Metric Grid, Pipeline, Theme System,
Compatibility, Evidence → Gap → Contribution, and Native Data slides. The Studio
starter intentionally exposes the Metric Grid path first so its edits, content
budgets, target variants, and write-back adapter can be proven end to end.

The CLI and Node facade select Yoga by default and never silently switch engines.
Callers may explicitly select the static engine. Studio's local service makes a
different explicit choice: it runs static/heuristic compilation inside a worker
that can be terminated at the request deadline. Both engines emit the same
non-geometric `LayoutNode` contract and are differentially tested on the
supported flex subset.

`@pptx-ui/react` evaluates React element trees through React's public
`react-dom/server` static renderer with zero private internals (supporting React
18 and 19). Supported hooks, context, and explicit rejections are documented in
[ADR 0019](../decisions/0019-public-react-static-evaluator.md).

Every editable object needs a stable semantic ID. The compiler carries those IDs
through diagnostics, layout, manifest records, PowerPoint object names, visual
selection, agent patches, and source maps. Missing or duplicate IDs are errors,
not an invitation to guess by screen position.

The experimental canvas offers a closed verb set (ADR 0009): select, type,
reorder Metric Grid cards, measure surviving gaps/padding, return a snapshotted
place to flow, and move already-placed hosts. In-flow cards cannot become
absolute from a drag. `localStorage["pptx-ui.studio.semanticCanvas"] === "0"`
falls back to inspector editing plus a view-only outline. Geometry and
return-to-flow are generated TSX only.

## Data lifecycle

- Studio binds its authenticated compiler to loopback only. It has no hosted
  account, cloud store, analytics endpoint, or remote asset fetcher in this
  alpha.
- Drafts remain in the browser's IndexedDB. Conflict handling preserves both
  copies until the user chooses one.
- Compile and import artifacts live in one bounded OS-temporary session and are
  removed when the local service closes. Completed run directories have count
  and time limits. Compile scheduling has a bounded pending queue and queue-wait
  deadline; a newer pending revision replaces the older one for the same
  document. Rendering runs in a worker that is terminated on timeout or close,
  and partial output is removed before later work proceeds.
- Source write-back is disabled unless a trusted launcher supplies a project
  root. Studio shows a diff for confirmation and validates a staged copy. It
  checks the authored file against the preview again before atomically replacing it.
- Product metrics are disabled by default and structurally reject content,
  filenames, paths, URLs, IDs, revisions, source locations, and serialized
  errors. See [Studio metrics](STUDIO_METRICS.md).

## Add a responsive pattern

1. Build the canonical component from public primitives and require stable IDs
   for every content-owned repeated item.
2. Declare the pattern's supported targets and content budget in the source
   registry.
3. Write a pure target composer that changes layout nodes while preserving
   content IDs. Never derive the next target from a previously composed target.
4. Add wide, standard, and portrait identity/layout fixtures plus overflow and
   reorder tests.
5. If in-place TSX editing is valuable, register a narrow declarative adapter
   for literal props. Refuse expressions or ambiguous source ownership.
6. Render the example and run the structural/viewer gates before documenting the
   pattern as supported.

See [Architecture](../ARCHITECTURE.md), [Compatibility](../COMPATIBILITY.md),
[Source write-back](SOURCE_WRITEBACK.md), and the
[Studio security model](STUDIO_SECURITY.md) for the underlying contracts.
