# ADR 0012: Connector routing lives in shared geometry

- Status: accepted
- Date: 2026-12-02

## Context

Connectors were routed in layout as a start point, an end point and bend
waypoints. Each renderer then drew its own lines and arrowheads. The three
outputs disagreed. PptxGenJS always wrote PowerPoint's medium line end (three
times the line width). The HTML preview used SVG markers eight line-widths
long, and its tip overshot the endpoint. The PNG preview drew a fixed six-pixel
head. The HTML preview also recomputed endpoints from node frames instead of
reading layout's geometry. An elbow exported to PowerPoint as one line per
segment. Lines ended exactly on node edges, and a `center` endpoint started
inside the node.

## Decision

`@pptx-ui/core` owns pure connector geometry in `connector-geometry.ts`:

- `routeConnector` turns two frames, endpoint sides, gaps, routing and corner
  radius into a slide-absolute path of `move`, `line`, `quad` and `cubic`
  commands, plus the label point.
- `arrowHeadSize` and `arrowHeadShape` reproduce PowerPoint's line ends: sizes
  `sm`, `md` and `lg` are 2×, 3× and 5× the line width, from a 2 pt base.
  Every arrowhead's tip sits on the endpoint.

Layout calls `routeConnector` and stores `path` on the layout connector. It
keeps `x1`–`y2` and `waypoints`. Renderers draw `path` and nothing else. PPTX
writes a straight path as a line preset. Any other path becomes one
custom-geometry shape with the native head and tail, sized by `w` and `len`.
HTML and PNG draw the same path and fill or stroke the shared head shapes.

Normalization resolves connector defaults once:

| Option          | Default                                      |
| --------------- | -------------------------------------------- |
| `width`         | 2 pt                                         |
| Color           | Muted foreground                             |
| `endArrow`      | `arrow` (open chevron)                       |
| `arrowSize`     | `lg`                                         |
| Gap at each end | 4 pt, plus the head radius for an `oval` end |
| Elbow `radius`  | 10 pt                                        |

### Shared sides

Several elbow or curved connectors on the same side of a node would
otherwise leave from one point and overlap for their first stub, a dashed
line drawn over a solid one. `resolveSlideConnectors` spreads them out
first. The connector whose other end lies closest to the side's middle keeps
that point. The others step 14 pt outward toward their own targets, so the
fan never crosses itself. `routeConnector` takes these as `fromOffset` and
`toOffset`. A straight `center` connector already leaves along its own ray
and is left alone. `Flowchart` goes further for a branching node: the main
branch keeps the forward face and the others leave from the node's top or
bottom vertex.

### Stroke style

The look follows Figma's line ends rather than PowerPoint's defaults:

- Every connector and line has round caps and round joins. PPTX gets
  `cap="rnd"` and `<a:round/>` through a post-process of the generated slide
  XML, keyed by the shape names of connectors and lines.
- The default head is an open chevron. Its length is one PowerPoint size step
  shorter than its width (`w="lg" len="med"`), which gives a wide, airy angle
  instead of a long dart.
- Previews stroke every head with the line width and round joins, so filled
  heads have softened corners. `connectorHead` insets the outline by half a
  stroke so the rounded tip lands on the endpoint. `connectorHeadTrim` and
  `trimConnectorPath` stop the line inside a filled head, so no round cap
  pokes through its tip.
- `connectorDashArray` sets dashes for round caps: five widths on, three off.
  PPTX writes the matching `<a:custDash><a:ds d="400000" sp="400000"/>`.
  Dots are zero-length dashes, which round caps turn into round dots.
- Heads scale with `width`, so a bolder line gets a bolder head at every size.

A `center` endpoint attaches to the side facing the other node, or to the
point where a straight line crosses the node's edge.

## Consequences

- Renderers still consume layout IR only. Core's helpers are pure math and
  import no renderer or layout implementation.
- Previews and the exported file agree on arrowhead size and position.
- A routed connector becomes one PowerPoint shape, not an attached `cxnSp`.
  Moving a node in PowerPoint does not reroute the line. This matches the
  previous segment-based export.
- PptxGenJS has no line-end size option. The renderer appends `w` and `len`
  to the arrow type value it passes through. Both are closed enums. A test
  asserts the emitted XML, so a PptxGenJS upgrade that escapes the value
  fails loudly.
- PowerPoint draws its own line ends. Their corners stay sharp, so the
  preview's softened filled heads are a close match, not an exact one.
- PowerPoint, Google Slides and Keynote rendering of custom-geometry
  connectors, round caps and the custom dash is unverified until the viewer
  matrix runs.
