# ADR 0008: Isolate the foreign PPTX template adapter

Date: 2026-08-21

## Status

Accepted

## Context

PPTX UI needs a preservation-oriented bridge for corporate templates without
turning PresentationML into its semantic authoring model. The chosen public API,
`@office-kit/pptx` 0.12.0, preserves unknown package parts and exposes the narrow
layout/placeholder mutations needed by the bridge, but declares Node >=22.18
while PPTX UI supports Node >=20.

## Decision

- Keep `TemplateSpec` and binding contracts in browser-safe `@pptx-ui/core`.
- Keep opaque foreign bytes and all OOXML-library values inside
  `@pptx-ui/node`/the authenticated local Studio service.
- Exact-pin `@office-kit/pptx` 0.12.0 as an optional dependency.
- Refuse template operations below Node 22.18 with a named diagnostic. Do not
  raise the repository engine.
- Run the existing ZIP central-directory safety scan before library parsing.
- Permit only explicit add-slide plus text/image placeholder binding in v1.
- Hash the source package and require the binding document to name that hash and
  current DeckSpec revision.
- Write only a new artifact. Preserve the original upload until the bounded
  template session expires.
- Hash package parts before/after and return a preservation report. Unknown
  parts may never be silently removed or rewritten.

## Consequences

Node 20 users retain every existing PPTX UI feature but cannot run the optional
template bridge. The browser sees stable semantic metadata rather than raw XML.
The adapter can be replaced without changing DeckSpec, and a dependency upgrade
must pass malicious-package, binding, preservation, viewer, and full gates.

This bridge makes no arbitrary-import promise. Unsupported shapes, SmartArt,
animations, OLE, charts, and other unmodeled content remain opaque OOXML and are
preserved rather than reconstructed.
