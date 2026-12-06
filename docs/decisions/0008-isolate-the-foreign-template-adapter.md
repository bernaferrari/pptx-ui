# ADR 0008: Isolate the foreign PPTX template adapter

Date: 2026-08-21
Updated: 2026-08-29

## Status

Accepted

The original decision used Office Kit 0.12.0. The current pin is 0.30.0 and the
repository supports Node 24.15+ (24.x) or 26+. See [Compatibility](../COMPATIBILITY.md)
for current viewer evidence.

## Context

PPTX UI needs a preservation-oriented bridge for corporate templates without
turning PresentationML into its semantic authoring model. The chosen public API,
`@office-kit/pptx` 0.12.0, preserves unknown package parts and exposes the narrow
layout/placeholder mutations needed by the bridge, but declares Node >=22.18
while PPTX UI's current repository baseline is Node >=22.

## Decision

- Keep `TemplateSpec` and binding contracts in browser-safe `@pptx-ui/core`.
- Keep opaque foreign bytes and all OOXML-library values inside
  `@pptx-ui/node`/the authenticated local Studio service.
- Exact-pin `@office-kit/pptx` 0.12.0 as an optional dependency.
- Refuse template operations below Node 22.18 with a named diagnostic. The
  repository-wide Node >=22 baseline remains independent from this optional
  adapter's narrower minor-version requirement.
- Run the existing ZIP central-directory safety scan before library parsing.
- Permit only explicit add-slide plus text/image placeholder binding in v1.
- Hash the source package and require the binding document to name that hash and
  current DeckSpec revision.
- Write only a new artifact. Preserve the original upload until the bounded
  template session expires.
- Hash package parts before/after and return a preservation report. Unknown
  parts may never be silently removed or rewritten.

## Consequences

Node 22.0–22.17 users retain every existing PPTX UI feature except the optional
template bridge. The browser sees stable semantic metadata rather than raw XML.
The adapter can be replaced without changing DeckSpec, and a dependency upgrade
must pass malicious-package, binding, preservation, viewer, and full gates.

This bridge makes no arbitrary-import promise. Unsupported shapes, SmartArt,
animations, OLE, charts, and other unmodeled content remain opaque OOXML and are
preserved rather than reconstructed.

The dependency upgrade advances the optional exact pin to 0.30.0. The template corpus and unknown-part preservation tests cover the same boundary.
