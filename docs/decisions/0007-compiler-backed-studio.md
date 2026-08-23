# ADR 0007: Compiler-backed Studio

- Status: accepted
- Date: 2026-08-21
- Updated: 2026-08-23

## Context

PPTX UI's authoring contract is a semantic presentation document, not a browser
layout or a collection of PowerPoint implementation details. The existing Vite
landing-page editor is useful for product exploration, but it must not become a
second layout engine or acquire arbitrary filesystem access while growing into
Studio.

The compiler already accepts `DeckSpec`, typed `DeckPatch` values provide
revision-checked edits and inverses, and the Node facade owns renderer output.
Studio needs a stable boundary that lets a browser request those outputs without
importing Node code or choosing an output path.

## Decision

1. Studio is an experimental compiler client, not a second layout engine.
2. Browser canonical state is `DeckSpec`; every edit is a revision-checked
   `DeckPatch` applied through the core patch model.
3. Node compilation is reached through a loopback-first Studio service. The
   website imports browser-safe `@pptx-ui/core` contracts and UI libraries only.
4. The service owns run-scoped temporary directories and returns fixed,
   root-relative artifact URLs. Clients never submit an output path, temporary
   path, current working directory, or other filesystem path.
5. Preview uses the actual HTML renderer inside a sandboxed iframe. It is not a
   lookalike website-CSS rendition of the slide.
6. Responsive targets are named compositions: `wide`, `standard`, and
   `portrait`. They are selected at compile time; they are not browser reflow.
7. Round trip is tiered: DeckSpec JSON first; then PPTX UI-owned PPTX files;
   then a template bridge; then bounded foreign-object import. No tier promises
   lossless arbitrary PPTX conversion.
8. Visual TSX write-back is constrained to literal/source-map-supported edits.
   Studio never silently overwrites arbitrary TSX code.
9. The initial loopback `POST /api/studio/runs` contract is synchronous: it
   returns `201` only after the fixed artifact set is complete. Internally, a
   bounded FIFO scheduler admits at most the configured number of distinct
   pending documents, replaces a superseded pending revision for the same
   document, and expires jobs that exceed the queue-wait limit. Queueing does
   not change the HTTP success contract.
10. Node-to-source metadata uses a separate, versioned
    `pptx-ui-source-map/v1` sidecar keyed by DeckSpec revision and explicit node
    ID. It is not a DeckSpec v1 field and is excluded from semantic revision
    hashing. Every mapped location stores a project-relative portable path,
    positive start position, optional complete end position, authored construct
    kind, and lowercase source-file SHA-256. Absolute paths are never written to
    portable artifacts.
11. Expanded primitive and component-invocation locations are separate source
    map fields. A component invocation does not prove that a semantic leaf maps
    to a caller literal; such edits require a named, registered pattern adapter.
12. Source-map schema changes require a new sidecar version. DeckSpec migration
    remains independent: v1 readers may ignore an absent or unknown sidecar,
    while write-back requires the sidecar revision to match the current
    DeckSpec revision and all referenced node IDs to exist.
13. Rendering runs in a worker thread. A request deadline terminates the worker,
    removes partial output, and releases the scheduler before later work starts.
    Closing Studio terminates active rendering, settles pending requests, and
    removes only the owned session directory.

## Consequences

### Positive

- One semantic source produces preview, diagnostics, layout, manifest, and
  native editable PPTX output.
- The browser/server seam is safe to expose locally and test independently.
- Target switching remains explicit, reproducible, and compatible with stable
  semantic IDs.
- The team can ship useful round-trip increments without overstating foreign
  PPTX support.

### Negative

- A Studio service is required for real compiler preview and export; static
  website hosting alone cannot produce native artifacts.
- The early editor is intentionally constrained to semantic operations and
  addressable patterns rather than free-form PowerPoint emulation.
- TSX write-back remains a deliberately limited capability.
- Portable files gain a second artifact to keep in sync when source write-back
  is desired; a missing sidecar degrades to generated TSX rather than making
  DeckSpec unreadable.

## Rejected alternatives

- **Import `@pptx-ui/node` or renderers directly into Vite.** This would put
  Node, renderer, and filesystem concerns in the browser bundle.
- **Send a caller-controlled output path to an HTTP or MCP endpoint.** It would
  make artifact writing an arbitrary local filesystem primitive.
- **Use the website CSS model as preview truth.** It would drift from compiler
  layout and hide rendering diagnostics.
- **Treat arbitrary browser viewport changes as responsive slide behavior.** A
  presentation canvas needs named, pattern-owned target compositions instead.
- **Promise general bidirectional PPTX conversion or arbitrary TSX rewriting.**
  Both require explicit coverage and preservation guarantees that do not exist
  yet.
